import os
import uuid
import difflib
import shutil
import re
from datetime import datetime
from io import BytesIO
from html import escape as html_escape, unescape as html_unescape
from xml.sax.saxutils import escape as xml_escape

from flask import Flask, render_template, request, send_file, jsonify
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.shared import RGBColor
from docx.oxml.ns import qn
import pdfplumber
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from reportlab.pdfbase.ttfonts import TTFont

app = Flask(__name__)
app.secret_key = os.urandom(24)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
UPLOAD_FOLDER = os.path.join(BASE_DIR, 'uploads')
ALLOWED_EXTENSIONS = {'docx', 'pdf'}

app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024

os.makedirs(UPLOAD_FOLDER, exist_ok=True)


def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS


DOCX_REVISION_VIEW = 'final_view'
DEL_COLOR = RGBColor(0xB9, 0x1C, 0x1C)
INS_COLOR = RGBColor(0x1D, 0x4E, 0xD8)
INLINE_TAG_PATTERN = re.compile(r'(<\/?(?:del|ins)\s*>)', re.IGNORECASE)
SCRIPT_SPLIT_PATTERN = re.compile(r'([\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]+)')
TITLE_PATTERN = re.compile(
    r'^\s*(?:第[一二三四五六七八九十百千0-9]+[章节条]|[一二三四五六七八九十]+、|（[一二三四五六七八九十0-9]+）|\([一二三四五六七八九十0-9]+\)|[0-9]+[.、])'
)

WORD_FONT_CN = '宋体'
WORD_FONT_EN = 'Times New Roman'

PDF_FONT_CN = 'SongCN'
PDF_FONT_EN = 'TimesEN'
PDF_FONT_CN_FALLBACK = 'STSong-Light'
PDF_FONT_EN_FALLBACK = 'Times-Roman'


def _register_pdf_fonts():
    cn_registered = False
    en_registered = False

    windows_font_dir = os.path.join(os.environ.get('WINDIR', r'C:\Windows'), 'Fonts')
    cn_candidates = [
        os.path.join(windows_font_dir, 'simsun.ttc'),
        os.path.join(windows_font_dir, 'simsun.ttf'),
    ]
    en_candidates = [
        os.path.join(windows_font_dir, 'times.ttf'),
        os.path.join(windows_font_dir, 'times.ttf'),
    ]

    for path in cn_candidates:
        if not os.path.exists(path):
            continue
        try:
            if path.lower().endswith('.ttc'):
                pdfmetrics.registerFont(TTFont(PDF_FONT_CN, path, subfontIndex=0))
            else:
                pdfmetrics.registerFont(TTFont(PDF_FONT_CN, path))
            cn_registered = True
            break
        except Exception:
            continue

    if not cn_registered:
        pdfmetrics.registerFont(UnicodeCIDFont(PDF_FONT_CN_FALLBACK))

    for path in en_candidates:
        if not os.path.exists(path):
            continue
        try:
            pdfmetrics.registerFont(TTFont(PDF_FONT_EN, path))
            en_registered = True
            break
        except Exception:
            continue

    return {
        'cn': PDF_FONT_CN if cn_registered else PDF_FONT_CN_FALLBACK,
        'en': PDF_FONT_EN if en_registered else PDF_FONT_EN_FALLBACK,
    }


PDF_FONTS = _register_pdf_fonts()


def _local_name(tag):
    if not tag:
        return ''
    if '}' in tag:
        return tag.rsplit('}', 1)[1]
    return tag


def _has_ancestor_with_name(node, names):
    parent = node.getparent()
    while parent is not None:
        if _local_name(parent.tag) in names:
            return True
        parent = parent.getparent()
    return False


def _include_docx_text_node(node, revision_view):
    inside_del = _has_ancestor_with_name(node, {'del', 'moveFrom'})
    inside_ins = _has_ancestor_with_name(node, {'ins', 'moveTo'})

    if revision_view == 'original_view':
        return not inside_ins
    if revision_view == 'all_markup_text':
        return True
    # final_view: include inserted content, exclude deleted/moved-from content.
    return not inside_del


def _extract_text_from_ooxml(root, revision_view=DOCX_REVISION_VIEW):
    parts = []
    for node in root.iter():
        name = _local_name(node.tag)

        if name in {'t', 'delText'}:
            if node.text and _include_docx_text_node(node, revision_view):
                parts.append(node.text)
        elif name == 'tab' and _include_docx_text_node(node, revision_view):
            parts.append('\t')
        elif name in {'br', 'cr'} and _include_docx_text_node(node, revision_view):
            parts.append('\n')

    return ''.join(parts)


def _extract_docx_paragraph_text(para, revision_view=DOCX_REVISION_VIEW):
    try:
        return _extract_text_from_ooxml(para._element, revision_view).strip()
    except Exception:
        return para.text.strip()


def _extract_docx_cell_text(cell, revision_view=DOCX_REVISION_VIEW):
    try:
        para_texts = []
        for para in cell.paragraphs:
            text = _extract_docx_paragraph_text(para, revision_view)
            if text:
                para_texts.append(text)
        return '\n'.join(para_texts).strip()
    except Exception:
        return cell.text.strip()


def _unique_row_cells(row, revision_view=DOCX_REVISION_VIEW):
    """Deduplicate cells for horizontally merged table cells in docx."""
    seen = set()
    cells = []
    for cell in row.cells:
        cid = id(cell._element)
        if cid not in seen:
            seen.add(cid)
            cells.append(_extract_docx_cell_text(cell, revision_view))
    return cells


def extract_from_docx(filepath, revision_view=DOCX_REVISION_VIEW):
    doc = Document(filepath)
    elements = []
    table_id = 0

    for element in doc.element.body:
        tag = element.tag.split('}')[-1] if '}' in element.tag else element.tag

        if tag == 'p':
            for para in doc.paragraphs:
                if para._element is element:
                    text = _extract_docx_paragraph_text(para, revision_view)
                    if text.strip():
                        elements.append({'type': 'para', 'text': text})
                    break
        elif tag == 'tbl':
            table_id += 1
            for table in doc.tables:
                if table._element is element:
                    for row_idx, row in enumerate(table.rows):
                        cells = _unique_row_cells(row, revision_view)
                        elements.append({
                            'type': 'table_row',
                            'text': '\t'.join(cells),
                            'cells': cells,
                            'table_id': table_id,
                            'row_idx': row_idx,
                        })
                    break

    return elements


def extract_from_pdf(filepath):
    elements = []
    table_id = 0
    with pdfplumber.open(filepath) as pdf:
        for page in pdf.pages:
            tables = page.find_tables()
            table_bboxes = [t.bbox for t in tables] if tables else []

            if tables:
                for tbl_obj in tables:
                    table_id += 1
                    data = tbl_obj.extract()
                    if data:
                        for row_idx, row_data in enumerate(data):
                            cells = [str(c).strip() if c else '' for c in row_data]
                            if any(cells):
                                elements.append({
                                    'type': 'table_row',
                                    'text': '\t'.join(cells),
                                    'cells': cells,
                                    'table_id': table_id,
                                    'row_idx': row_idx,
                                })

                non_table_text = page.filter(
                    lambda obj: not any(
                        bbox[0] - 2 <= obj.get('x0', 0) <= bbox[2] + 2 and
                        bbox[1] - 2 <= obj.get('top', 0) <= bbox[3] + 2
                        for bbox in table_bboxes
                    )
                ).extract_text()
                if non_table_text:
                    for line in non_table_text.split('\n'):
                        if line.strip():
                            elements.append({'type': 'para', 'text': line.strip()})
            else:
                text = page.extract_text()
                if text:
                    for line in text.split('\n'):
                        if line.strip():
                            elements.append({'type': 'para', 'text': line.strip()})
    return elements


def extract_content(filepath):
    ext = filepath.rsplit('.', 1)[1].lower()
    if ext == 'docx':
        return extract_from_docx(filepath)
    elif ext == 'pdf':
        return extract_from_pdf(filepath)
    return []


TOKEN_PATTERN = re.compile(
    r'([\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff])'
    r'|([A-Za-z0-9_]+(?:[.\-/:][A-Za-z0-9_]+)*)'
    r'|(\s+)'
    r'|(.)',
    re.UNICODE,
)


def _tokenize_for_diff(text):
    """Hybrid tokenizer: CJK per char, latin words, punctuation and spaces."""
    if not text:
        return []

    tokens = []
    for match in TOKEN_PATTERN.finditer(text):
        token = next((grp for grp in match.groups() if grp is not None), '')
        if token:
            tokens.append(token)
    return tokens


def word_diff(old_text, new_text):
    """Compute word-level diff and return HTML for both sides."""
    old_words = _tokenize_for_diff(old_text)
    new_words = _tokenize_for_diff(new_text)

    if not old_words and not new_words:
        return '', ''

    sm = difflib.SequenceMatcher(None, old_words, new_words)
    old_parts = []
    new_parts = []

    for op, i1, i2, j1, j2 in sm.get_opcodes():
        if op == 'equal':
            text = ''.join(old_words[i1:i2])
            old_parts.append(html_escape(text))
            new_parts.append(html_escape(text))
        elif op == 'replace':
            old_t = ''.join(old_words[i1:i2])
            new_t = ''.join(new_words[j1:j2])
            old_parts.append(f'<del>{html_escape(old_t)}</del>')
            new_parts.append(f'<ins>{html_escape(new_t)}</ins>')
        elif op == 'delete':
            old_t = ''.join(old_words[i1:i2])
            old_parts.append(f'<del>{html_escape(old_t)}</del>')
        elif op == 'insert':
            new_t = ''.join(new_words[j1:j2])
            new_parts.append(f'<ins>{html_escape(new_t)}</ins>')

    return ''.join(old_parts), ''.join(new_parts)


def table_row_diff(old_cells, new_cells):
    """Cell-level diff for table rows. Returns (old_cells_html, new_cells_html)."""
    max_cells = max(len(old_cells), len(new_cells))
    old_html = []
    new_html = []
    for i in range(max_cells):
        old_c = old_cells[i] if i < len(old_cells) else ''
        new_c = new_cells[i] if i < len(new_cells) else ''
        if old_c == new_c:
            old_html.append(html_escape(old_c))
            new_html.append(html_escape(new_c))
        else:
            o_h, n_h = word_diff(old_c, new_c)
            old_html.append(o_h)
            new_html.append(n_h)
    return old_html, new_html


def _element_side(el, status):
    """Build one side's data (left or right) for an aligned row."""
    if el is None:
        return '', None, 'empty'
    if el['type'] == 'table_row':
        cells = el.get('cells', [])
        if status == 'del':
            cells_html = [f'<del>{html_escape(c)}</del>' for c in cells]
        elif status == 'ins':
            cells_html = [f'<ins>{html_escape(c)}</ins>' for c in cells]
        else:
            cells_html = [html_escape(c) for c in cells]
        return '', cells_html, 'table_row'
    else:
        text = el['text']
        if status == 'del':
            return f'<del>{html_escape(text)}</del>', None, 'para'
        elif status == 'ins':
            return f'<ins>{html_escape(text)}</ins>', None, 'para'
        return html_escape(text), None, 'para'


def compute_comparison(old_elements, new_elements):
    old_texts = [e['text'] for e in old_elements]
    new_texts = [e['text'] for e in new_elements]

    sm = difflib.SequenceMatcher(None, old_texts, new_texts)
    opcodes = sm.get_opcodes()

    aligned = []
    changes = []
    change_id = 0
    lln = 0
    rln = 0

    for op, i1, i2, j1, j2 in opcodes:
        if op == 'equal':
            for k in range(i2 - i1):
                lln += 1
                rln += 1
                old_el = old_elements[i1 + k]
                new_el = new_elements[j1 + k]
                l_text, l_cells, l_type = _element_side(old_el, 'eq')
                r_text, r_cells, r_type = _element_side(new_el, 'eq')
                aligned.append({
                    'left': l_text, 'right': r_text,
                    'lc': l_cells, 'rc': r_cells,
                    'ltp': l_type, 'rtp': r_type,
                    'lt': 'eq', 'rt': 'eq',
                    'cid': 0, 'lln': lln, 'rln': rln,
                })
        elif op == 'replace':
            change_id += 1
            old_count = i2 - i1
            new_count = j2 - j1
            max_count = max(old_count, new_count)

            for k in range(max_count):
                row = {'cid': change_id}
                if k < old_count and k < new_count:
                    lln += 1
                    rln += 1
                    old_el = old_elements[i1 + k]
                    new_el = new_elements[j1 + k]

                    if old_el['type'] == 'table_row' and new_el['type'] == 'table_row':
                        lc_html, rc_html = table_row_diff(
                            old_el.get('cells', []), new_el.get('cells', []))
                        row.update({
                            'left': '', 'right': '',
                            'lc': lc_html, 'rc': rc_html,
                            'ltp': 'table_row', 'rtp': 'table_row',
                            'lt': 'chg', 'rt': 'chg',
                            'lln': lln, 'rln': rln,
                        })
                    else:
                        old_html, new_html = word_diff(old_el['text'], new_el['text'])
                        row.update({
                            'left': old_html, 'right': new_html,
                            'lc': None, 'rc': None,
                            'ltp': old_el['type'], 'rtp': new_el['type'],
                            'lt': 'chg', 'rt': 'chg',
                            'lln': lln, 'rln': rln,
                        })
                elif k < old_count:
                    lln += 1
                    old_el = old_elements[i1 + k]
                    l_text, l_cells, l_type = _element_side(old_el, 'del')
                    row.update({
                        'left': l_text, 'right': '',
                        'lc': l_cells, 'rc': None,
                        'ltp': l_type, 'rtp': 'empty',
                        'lt': 'del', 'rt': 'emp',
                        'lln': lln, 'rln': 0,
                    })
                else:
                    rln += 1
                    new_el = new_elements[j1 + k]
                    r_text, r_cells, r_type = _element_side(new_el, 'ins')
                    row.update({
                        'left': '', 'right': r_text,
                        'lc': None, 'rc': r_cells,
                        'ltp': 'empty', 'rtp': r_type,
                        'lt': 'emp', 'rt': 'ins',
                        'lln': 0, 'rln': rln,
                    })
                aligned.append(row)

            changes.append({
                'id': change_id, 'type': 'REPLACED',
                'oc': old_count, 'nc': new_count,
                'preview': (new_elements[j1]['text'] if new_count > 0
                            else old_elements[i1]['text'])[:80]
            })
        elif op == 'delete':
            change_id += 1
            for k in range(i1, i2):
                lln += 1
                old_el = old_elements[k]
                l_text, l_cells, l_type = _element_side(old_el, 'del')
                aligned.append({
                    'left': l_text, 'right': '',
                    'lc': l_cells, 'rc': None,
                    'ltp': l_type, 'rtp': 'empty',
                    'lt': 'del', 'rt': 'emp',
                    'cid': change_id, 'lln': lln, 'rln': 0,
                })
            changes.append({
                'id': change_id, 'type': 'DELETED',
                'oc': i2 - i1, 'nc': 0,
                'preview': old_elements[i1]['text'][:80]
            })
        elif op == 'insert':
            change_id += 1
            for k in range(j1, j2):
                rln += 1
                new_el = new_elements[k]
                r_text, r_cells, r_type = _element_side(new_el, 'ins')
                aligned.append({
                    'left': '', 'right': r_text,
                    'lc': None, 'rc': r_cells,
                    'ltp': 'empty', 'rtp': r_type,
                    'lt': 'emp', 'rt': 'ins',
                    'cid': change_id, 'lln': 0, 'rln': rln,
                })
            changes.append({
                'id': change_id, 'type': 'INSERTED',
                'oc': 0, 'nc': j2 - j1,
                'preview': new_elements[j1]['text'][:80]
            })

    return {
        'aligned': aligned,
        'changes': changes,
        'total': len(changes)
    }


def _html_to_runs(fragment):
    """Parse lightweight <del>/<ins> markup into styled text runs."""
    if fragment is None:
        fragment = ''

    normalized = re.sub(r'<br\s*/?>', '\n', str(fragment), flags=re.IGNORECASE)
    parts = INLINE_TAG_PATTERN.split(normalized)
    in_del = False
    in_ins = False
    runs = []

    for part in parts:
        token = part.lower().strip()
        if token == '<del>':
            in_del = True
            continue
        if token == '</del>':
            in_del = False
            continue
        if token == '<ins>':
            in_ins = True
            continue
        if token == '</ins>':
            in_ins = False
            continue
        if not part:
            continue

        text = html_unescape(part).replace('\u00a0', ' ')
        if not text:
            continue

        if runs and runs[-1][1] == in_del and runs[-1][2] == in_ins:
            runs[-1] = (runs[-1][0] + text, in_del, in_ins)
        else:
            runs.append((text, in_del, in_ins))

    return runs


def _split_text_by_script(text):
    if not text:
        return []
    parts = SCRIPT_SPLIT_PATTERN.split(text)
    chunks = []
    for part in parts:
        if not part:
            continue
        is_cjk = bool(SCRIPT_SPLIT_PATTERN.fullmatch(part))
        chunks.append((part, is_cjk))
    return chunks


def _plain_text_from_fragment(fragment):
    runs = _html_to_runs(fragment)
    plain = ''.join(text for text, _, _ in runs)
    return re.sub(r'\s+', ' ', plain).strip()


def _extract_table_header_if_same(left_cells, right_cells):
    if not left_cells or not right_cells:
        return None, left_cells, right_cells

    left_header = left_cells[0]
    right_header = right_cells[0]
    if _plain_text_from_fragment(left_header) == _plain_text_from_fragment(right_header):
        return left_header, left_cells[1:], right_cells[1:]
    return None, left_cells, right_cells


def _normalize_row_for_export(row):
    left_type = row.get('ltp', '')
    right_type = row.get('rtp', '')
    left_text = row.get('left', '')
    right_text = row.get('right', '')
    left_cells = row.get('lc') or []
    right_cells = row.get('rc') or []

    return {
        'left': left_text,
        'right': right_text,
        'left_type': left_type,
        'right_type': right_type,
        'left_cells': left_cells,
        'right_cells': right_cells,
        'left_plain': _plain_text_from_fragment(left_text),
        'right_plain': _plain_text_from_fragment(right_text),
    }


def _is_heading_text(text):
    plain = _plain_text_from_fragment(text)
    if not plain or len(plain) > 120:
        return False
    return bool(TITLE_PATTERN.match(plain))


def _is_same_title_row(row_data):
    if row_data.get('left_type') != 'para' or row_data.get('right_type') != 'para':
        return False
    if row_data.get('left_plain') != row_data.get('right_plain'):
        return False
    return _is_heading_text(row_data.get('left', ''))


def _build_export_blocks(comparison):
    blocks = []
    current_block = None

    for row in comparison.get('aligned', []):
        row_data = _normalize_row_for_export(row)
        if _is_same_title_row(row_data):
            block_type = 'title'
        else:
            is_table_row = (
                row_data.get('left_type') == 'table_row' or
                row_data.get('right_type') == 'table_row'
            )
            block_type = 'table' if is_table_row else 'para'

        if current_block and current_block['type'] == block_type:
            current_block['rows'].append(row_data)
            continue

        current_block = {'type': block_type, 'rows': [row_data]}
        blocks.append(current_block)

    return blocks


def _row_cell(row_data, side, idx):
    cells = row_data.get('left_cells', []) if side == 'left' else row_data.get('right_cells', [])
    return cells[idx] if idx < len(cells) else ''


def _first_nonempty_fragment(fragments, fallback):
    for frag in fragments:
        if _plain_text_from_fragment(frag):
            return frag
    return fallback


def _prepare_table_columns(table_rows):
    if not table_rows:
        return [], []

    max_cols = 0
    for row in table_rows:
        max_cols = max(max_cols, len(row.get('left_cells', [])), len(row.get('right_cells', [])))

    if max_cols == 0:
        return [], table_rows

    header_row = table_rows[0]
    data_rows = table_rows
    row_is_header = len(table_rows) > 1
    if row_is_header:
        header_equal = True
        short_header = True
        has_header_text = False
        for idx in range(max_cols):
            ltxt = _row_cell(header_row, 'left', idx)
            rtxt = _row_cell(header_row, 'right', idx)
            if _plain_text_from_fragment(ltxt) != _plain_text_from_fragment(rtxt):
                header_equal = False
            if max(len(_plain_text_from_fragment(ltxt)), len(_plain_text_from_fragment(rtxt))) > 40:
                short_header = False
            if _plain_text_from_fragment(ltxt) or _plain_text_from_fragment(rtxt):
                has_header_text = True
        row_is_header = header_equal and short_header and has_header_text

    if row_is_header:
        data_rows = table_rows[1:]

    columns = []
    for idx in range(max_cols):
        default_name = f'列{idx + 1}'
        header_frag = _first_nonempty_fragment(
            [_row_cell(header_row, 'left', idx), _row_cell(header_row, 'right', idx)],
            default_name,
        ) if row_is_header else default_name

        same_all = True
        probe_rows = data_rows if data_rows else table_rows
        for row in probe_rows:
            if _plain_text_from_fragment(_row_cell(row, 'left', idx)) != _plain_text_from_fragment(_row_cell(row, 'right', idx)):
                same_all = False
                break

        if same_all:
            columns.append({
                'kind': 'shared',
                'idx': idx,
                'label': header_frag,
            })
        else:
            columns.append({
                'kind': 'diff',
                'idx': idx,
                'label_old': f'{header_frag}（旧）',
                'label_new': f'{header_frag}（新）',
            })

    return columns, data_rows


def _docx_set_portrait(section):
    section.orientation = WD_ORIENT.PORTRAIT
    section.page_width, section.page_height = min(section.page_width, section.page_height), max(
        section.page_width, section.page_height
    )


def _write_runs_to_docx(paragraph, fragment):
    runs = _html_to_runs(fragment)
    if not runs:
        paragraph.add_run('')
        return

    for text, is_del, is_ins in runs:
        for segment, is_cjk in _split_text_by_script(text):
            run = paragraph.add_run(segment)
            run.font.name = WORD_FONT_EN
            run._element.rPr.rFonts.set(qn('w:ascii'), WORD_FONT_EN)
            run._element.rPr.rFonts.set(qn('w:hAnsi'), WORD_FONT_EN)
            run._element.rPr.rFonts.set(qn('w:eastAsia'), WORD_FONT_CN if is_cjk else WORD_FONT_EN)
            if is_del:
                run.font.strike = True
                run.font.color.rgb = DEL_COLOR
            if is_ins:
                run.font.underline = True
                run.font.color.rgb = INS_COLOR


def _write_side_to_docx(cell, row_data, side):
    if side == 'left':
        row_type = row_data.get('left_type')
        text_fragment = row_data.get('left', '')
        cell_fragments = row_data.get('left_cells') or []
    else:
        row_type = row_data.get('right_type')
        text_fragment = row_data.get('right', '')
        cell_fragments = row_data.get('right_cells') or []

    paragraph = cell.paragraphs[0]
    paragraph.text = ''

    if row_type == 'table_row' and cell_fragments:
        for idx, frag in enumerate(cell_fragments):
            if idx > 0:
                paragraph.add_run(' | ')
            _write_runs_to_docx(paragraph, frag)
        return

    _write_runs_to_docx(paragraph, text_fragment)


def build_word_export(comparison, old_filename, new_filename):
    doc = Document()
    _docx_set_portrait(doc.sections[0])

    doc.add_heading('文档对比结果', level=1)
    summary = doc.add_paragraph()
    summary.add_run(f'旧版文件: {old_filename}\n')
    summary.add_run(f'新版文件: {new_filename}\n')
    summary.add_run(f'导出时间: {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}')

    for block in _build_export_blocks(comparison):
        if block['type'] == 'title':
            for row_data in block['rows']:
                para = doc.add_paragraph()
                _write_runs_to_docx(para, row_data.get('left', ''))
            doc.add_paragraph('')
            continue

        if block['type'] == 'para':
            table = doc.add_table(rows=1, cols=2)
            table.style = 'Table Grid'
            head = table.rows[0].cells
            head[0].text = f'旧版: {old_filename}'
            head[1].text = f'新版: {new_filename}'

            for row_data in block['rows']:
                tr = table.add_row().cells
                _write_runs_to_docx(tr[0].paragraphs[0], row_data.get('left', ''))
                _write_runs_to_docx(tr[1].paragraphs[0], row_data.get('right', ''))
            doc.add_paragraph('')
            continue

        columns, data_rows = _prepare_table_columns(block['rows'])
        total_cols = sum(1 if col['kind'] == 'shared' else 2 for col in columns)
        if total_cols == 0:
            continue

        table = doc.add_table(rows=1, cols=total_cols)
        table.style = 'Table Grid'
        head_cells = table.rows[0].cells
        col_ptr = 0
        for col in columns:
            if col['kind'] == 'shared':
                _write_runs_to_docx(head_cells[col_ptr].paragraphs[0], col['label'])
                col_ptr += 1
            else:
                _write_runs_to_docx(head_cells[col_ptr].paragraphs[0], col['label_old'])
                _write_runs_to_docx(head_cells[col_ptr + 1].paragraphs[0], col['label_new'])
                col_ptr += 2

        for row_data in data_rows:
            tr = table.add_row().cells
            col_ptr = 0
            for col in columns:
                idx = col['idx']
                if col['kind'] == 'shared':
                    shared_val = _row_cell(row_data, 'left', idx) or _row_cell(row_data, 'right', idx)
                    _write_runs_to_docx(tr[col_ptr].paragraphs[0], shared_val)
                    col_ptr += 1
                else:
                    _write_runs_to_docx(tr[col_ptr].paragraphs[0], _row_cell(row_data, 'left', idx))
                    _write_runs_to_docx(tr[col_ptr + 1].paragraphs[0], _row_cell(row_data, 'right', idx))
                    col_ptr += 2

        doc.add_paragraph('')

    buffer = BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer


def _runs_to_pdf_markup(fragment):
    runs = _html_to_runs(fragment)
    if not runs:
        return '&nbsp;'

    parts = []
    for text, is_del, is_ins in runs:
        for segment, is_cjk in _split_text_by_script(text):
            escaped = xml_escape(segment).replace('\n', '<br/>')
            font_name = PDF_FONTS['cn'] if is_cjk else PDF_FONTS['en']
            if is_del:
                parts.append(f'<font name="{font_name}" color="#B91C1C">{escaped}</font>')
            elif is_ins:
                parts.append(f'<font name="{font_name}" color="#1D4ED8"><u>{escaped}</u></font>')
            else:
                parts.append(f'<font name="{font_name}">{escaped}</font>')
    return ''.join(parts) or '&nbsp;'


def _build_pdf_side_markup(row_data, side):
    if side == 'left':
        row_type = row_data.get('left_type')
        text_fragment = row_data.get('left', '')
        cell_fragments = row_data.get('left_cells') or []
    else:
        row_type = row_data.get('right_type')
        text_fragment = row_data.get('right', '')
        cell_fragments = row_data.get('right_cells') or []

    if row_type == 'table_row' and cell_fragments:
        joined = []
        for idx, frag in enumerate(cell_fragments):
            if idx > 0:
                joined.append('<font color="#64748B"> | </font>')
            joined.append(_runs_to_pdf_markup(frag))
        return ''.join(joined) or '&nbsp;'

    return _runs_to_pdf_markup(text_fragment)


def _append_pdf_table(story, table_rows, col_widths):
    if len(table_rows) <= 1:
        return
    pdf_table = Table(
        table_rows,
        colWidths=col_widths,
        repeatRows=1,
    )
    pdf_table.setStyle(
        TableStyle([
            ('GRID', (0, 0), (-1, -1), 0.4, colors.HexColor('#CBD5E1')),
            ('VALIGN', (0, 0), (-1, -1), 'TOP'),
            ('LEFTPADDING', (0, 0), (-1, -1), 6),
            ('RIGHTPADDING', (0, 0), (-1, -1), 6),
            ('TOPPADDING', (0, 0), (-1, -1), 4),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 4),
        ])
    )
    story.append(pdf_table)


def build_pdf_export(comparison, old_filename, new_filename):
    buffer = BytesIO()
    doc = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        leftMargin=24,
        rightMargin=24,
        topMargin=24,
        bottomMargin=24,
    )

    normal = ParagraphStyle(
        'NormalCn',
        fontName=PDF_FONTS['cn'],
        fontSize=10,
        leading=14,
        wordWrap='CJK',
    )
    block_title = ParagraphStyle(
        'BlockTitle',
        parent=normal,
        fontSize=11,
        leading=15,
        spaceAfter=4,
    )
    title_style = ParagraphStyle(
        'TitleCn',
        parent=normal,
        fontSize=14,
        leading=18,
        spaceAfter=8,
    )

    story = [
        Paragraph(_runs_to_pdf_markup('文档对比结果'), title_style),
        Paragraph(_runs_to_pdf_markup(f'旧版文件: {old_filename}'), normal),
        Paragraph(_runs_to_pdf_markup(f'新版文件: {new_filename}'), normal),
        Paragraph(_runs_to_pdf_markup(f'导出时间: {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}'), normal),
        Spacer(1, 10),
    ]

    for block in _build_export_blocks(comparison):
        if block['type'] == 'title':
            for row_data in block['rows']:
                story.append(Paragraph(_runs_to_pdf_markup(row_data.get('left', '')), block_title))
            story.append(Spacer(1, 6))
            continue

        if block['type'] == 'para':
            story.append(Paragraph(_runs_to_pdf_markup('段落对比'), block_title))
            para_rows = [[
                Paragraph(_runs_to_pdf_markup(f'旧版: {old_filename}'), normal),
                Paragraph(_runs_to_pdf_markup(f'新版: {new_filename}'), normal),
            ]]
            for row_data in block['rows']:
                para_rows.append([
                    Paragraph(_build_pdf_side_markup(row_data, 'left'), normal),
                    Paragraph(_build_pdf_side_markup(row_data, 'right'), normal),
                ])
            para_table = Table(
                para_rows,
                colWidths=[doc.width * 0.5, doc.width * 0.5],
                repeatRows=1,
            )
            para_table.setStyle(
                TableStyle([
                    ('GRID', (0, 0), (-1, -1), 0.4, colors.HexColor('#CBD5E1')),
                    ('VALIGN', (0, 0), (-1, -1), 'TOP'),
                    ('LEFTPADDING', (0, 0), (-1, -1), 6),
                    ('RIGHTPADDING', (0, 0), (-1, -1), 6),
                    ('TOPPADDING', (0, 0), (-1, -1), 4),
                    ('BOTTOMPADDING', (0, 0), (-1, -1), 4),
                ])
            )
            story.append(para_table)
            story.append(Spacer(1, 8))
            continue

        story.append(Paragraph(_runs_to_pdf_markup('表格对比'), block_title))
        columns, data_rows = _prepare_table_columns(block['rows'])
        if not columns:
            continue

        header_row = []
        col_widths = []
        column_count = sum(1 if col['kind'] == 'shared' else 2 for col in columns)
        for col in columns:
            if col['kind'] == 'shared':
                header_row.append(Paragraph(_runs_to_pdf_markup(col['label']), normal))
                col_widths.append(doc.width / column_count)
            else:
                header_row.append(Paragraph(_runs_to_pdf_markup(col['label_old']), normal))
                header_row.append(Paragraph(_runs_to_pdf_markup(col['label_new']), normal))
                col_widths.extend([doc.width / column_count, doc.width / column_count])

        table_rows = [header_row]
        for row_data in data_rows:
            max_plain_len = max(
                len(_plain_text_from_fragment(row_data.get('left', ''))),
                len(_plain_text_from_fragment(row_data.get('right', ''))),
                max((len(_plain_text_from_fragment(c)) for c in row_data.get('left_cells', [])), default=0),
                max((len(_plain_text_from_fragment(c)) for c in row_data.get('right_cells', [])), default=0),
            )

            if max_plain_len > 1200:
                _append_pdf_table(story, table_rows, col_widths)
                table_rows = [header_row]
                story.append(Paragraph(_runs_to_pdf_markup('长文本行（段落方式展示）'), block_title))
                for col in columns:
                    idx = col['idx']
                    if col['kind'] == 'shared':
                        shared_val = _row_cell(row_data, 'left', idx) or _row_cell(row_data, 'right', idx)
                        story.append(Paragraph(_runs_to_pdf_markup(col['label']), block_title))
                        story.append(Paragraph(_runs_to_pdf_markup(shared_val), normal))
                    else:
                        story.append(Paragraph(_runs_to_pdf_markup(col['label_old']), block_title))
                        story.append(Paragraph(_runs_to_pdf_markup(_row_cell(row_data, 'left', idx)), normal))
                        story.append(Paragraph(_runs_to_pdf_markup(col['label_new']), block_title))
                        story.append(Paragraph(_runs_to_pdf_markup(_row_cell(row_data, 'right', idx)), normal))
                story.append(Spacer(1, 6))
                continue

            pdf_row = []
            for col in columns:
                idx = col['idx']
                if col['kind'] == 'shared':
                    shared_val = _row_cell(row_data, 'left', idx) or _row_cell(row_data, 'right', idx)
                    pdf_row.append(Paragraph(_runs_to_pdf_markup(shared_val), normal))
                else:
                    pdf_row.append(Paragraph(_runs_to_pdf_markup(_row_cell(row_data, 'left', idx)), normal))
                    pdf_row.append(Paragraph(_runs_to_pdf_markup(_row_cell(row_data, 'right', idx)), normal))
            table_rows.append(pdf_row)

        _append_pdf_table(story, table_rows, col_widths)
        story.append(Spacer(1, 8))

    doc.build(story)
    buffer.seek(0)
    return buffer


def _ensure_valid_pdf_buffer(buffer):
    data = buffer.getvalue()
    if len(data) < 256:
        raise ValueError('PDF 文件内容为空')
    if not data.startswith(b'%PDF-'):
        raise ValueError('PDF 文件头无效')


def _ensure_valid_docx_buffer(buffer):
    data = buffer.getvalue()
    if len(data) < 256:
        raise ValueError('Word 文件内容为空')
    if not data.startswith(b'PK'):
        raise ValueError('Word 文件头无效')


@app.route('/')
def index():
    return render_template('index.html')


@app.route('/compare', methods=['POST'])
def compare():
    if 'old_file' not in request.files or 'new_file' not in request.files:
        return render_template('index.html', error='请上传两个文件')

    old_file = request.files['old_file']
    new_file = request.files['new_file']

    if not old_file.filename or not new_file.filename:
        return render_template('index.html', error='请选择两个文件')

    if not allowed_file(old_file.filename) or not allowed_file(new_file.filename):
        return render_template('index.html', error='不支持的文件格式，请上传 .docx 或 .pdf 文件')

    session_id = str(uuid.uuid4())
    session_dir = os.path.join(app.config['UPLOAD_FOLDER'], session_id)
    os.makedirs(session_dir, exist_ok=True)

    try:
        old_ext = old_file.filename.rsplit('.', 1)[1].lower()
        new_ext = new_file.filename.rsplit('.', 1)[1].lower()

        old_path = os.path.join(session_dir, f'old.{old_ext}')
        new_path = os.path.join(session_dir, f'new.{new_ext}')

        old_file.save(old_path)
        new_file.save(new_path)

        old_elements = extract_content(old_path)
        new_elements = extract_content(new_path)

        comparison = compute_comparison(old_elements, new_elements)

        return render_template(
            'result.html',
            old_filename=old_file.filename,
            new_filename=new_file.filename,
            comparison=comparison,
            total_changes=comparison['total']
        )
    except Exception as e:
        return render_template('index.html', error=f'处理文件时出错: {str(e)}')
    finally:
        shutil.rmtree(session_dir, ignore_errors=True)


@app.route('/download', methods=['POST'])
def download():
    payload = request.get_json(silent=True) or {}
    file_format = (payload.get('format') or '').lower()
    comparison = payload.get('comparison') or {}
    old_filename = payload.get('old_filename') or 'old_file'
    new_filename = payload.get('new_filename') or 'new_file'

    if file_format not in {'word', 'pdf'}:
        return jsonify({'error': '不支持的下载格式'}), 400
    if not isinstance(comparison, dict) or not isinstance(comparison.get('aligned'), list):
        return jsonify({'error': '对比数据无效'}), 400

    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')

    try:
        if file_format == 'word':
            output = build_word_export(comparison, old_filename, new_filename)
            _ensure_valid_docx_buffer(output)
            return send_file(
                output,
                as_attachment=True,
                download_name=f'compare_result_{timestamp}.docx',
                mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
            )

        output = build_pdf_export(comparison, old_filename, new_filename)
        _ensure_valid_pdf_buffer(output)
        return send_file(
            output,
            as_attachment=True,
            download_name=f'compare_result_{timestamp}.pdf',
            mimetype='application/pdf',
        )
    except Exception as e:
        error_text = str(e)
        if 'font' in error_text.lower() or 'ttf' in error_text.lower():
            detail = '字体加载失败，请检查字体文件配置'
        elif 'paragraph' in error_text.lower() or 'markup' in error_text.lower():
            detail = 'PDF 内容渲染失败，请检查差异标记格式'
        else:
            detail = '导出服务异常'
        return jsonify({'error': f'{detail}: {error_text}'}), 500


if __name__ == '__main__':
    app.run(debug=True, port=5000)
