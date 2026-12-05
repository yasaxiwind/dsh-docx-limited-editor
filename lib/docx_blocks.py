#!/usr/bin/env python3
"""Restricted DOCX text editing for dsh-docx-limited-editor.

Commands
--------
read  <path>
    Print JSON: {"ok": true, "blocks": [...], "stats": {...}}
save  <path>
    Read {"edits": [{"id": "...", "text": "..."}]} from stdin, apply the text
    edits that the same rules accept, write the document back atomically, and
    print {"ok": true, "applied": [...], "changed": [...]}.

The only mutation this script performs is replacing the text of a paragraph
that also passed the read rules: the text is rebuilt run by run, keeping each
run's formatting, while paragraph styles, numbering, images, headers, footers,
footnotes, tracked changes, inline comment anchors, bookmarks, symbols and field
characters are never rewritten (such paragraphs are read-only).

Block reasons are stable machine codes (see REASON_* constants); the browser
half maps them to localized text, so this module carries no display copy.
"""

import copy
import difflib
import json
import os
import sys
import tempfile

from lxml import etree

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.table import Table, _Cell
from docx.text.paragraph import Paragraph
from docx.text.run import Run

# Stable reason codes; the client owns their localized text.
REASON_TRACKED_CHANGES = 'tracked-changes'
REASON_FIELD = 'field'
REASON_DRAWING = 'drawing'
REASON_CONTENT_CONTROL = 'content-control'
REASON_HYPERLINK = 'hyperlink'
REASON_INLINE_MARK = 'inline-mark'
REASON_LINE_BREAK = 'line-break'
REASON_EMPTY_PARAGRAPH = 'empty-paragraph'
REASON_MERGED_CELL = 'merged-cell'
REASON_NOTE_REFERENCE = 'note-reference'

# A run child that carries no text and can be dropped when its run is rebuilt.
SAFE_RUN_CHILDREN = frozenset((qn('w:rPr'), qn('w:t'), qn('w:lastRenderedPageBreak')))
# Run children that carry text or structure; a paragraph with one is refused.
LINE_BREAK_RUN_CHILDREN = frozenset((qn('w:br'), qn('w:tab')))
FIELD_RUN_CHILDREN = frozenset((qn('w:fldChar'), qn('w:instrText')))

# XPath groups, checked in order; the first match names the reason.
REFUSE_XPATH = (
    (('.//w:ins', './/w:del', './/w:moveFrom', './/w:moveTo', './/w:rPrChange'), REASON_TRACKED_CHANGES),
    (('.//w:fldSimple', './/w:instrText', './/w:fldChar'), REASON_FIELD),
    (('.//w:footnoteReference', './/w:endnoteReference'), REASON_NOTE_REFERENCE),
    (('.//w:drawing', './/w:pict', './/w:object'), REASON_DRAWING),
    (('.//w:sdt',), REASON_CONTENT_CONTROL),
    (('.//w:hyperlink',), REASON_HYPERLINK),
    (('.//w:commentReference', './/w:commentRangeStart', './/w:commentRangeEnd', './/w:smartTag'),
     REASON_INLINE_MARK),
)


class Refused(Exception):
    """The block cannot be edited, or the edit would destroy formatting."""

    def __init__(self, message, code='refused'):
        super().__init__(message)
        self.code = code


class WriteFailure(Exception):
    """A write that failed, with the stage-specific reason code."""

    def __init__(self, code, message):
        super().__init__(message)
        self.code = code


VERTICAL_ALIGN_VALUES = ('superscript', 'subscript')


def direct_runs(paragraph_el):
    """The paragraph's own runs, ignoring runs inside hyperlinks or fields."""
    return [child for child in paragraph_el if child.tag == qn('w:r')]


def run_text(run):
    """Visible text of one run, including its text-bearing special elements."""
    parts = []
    for child in run:
        if child.tag == qn('w:t'):
            parts.append(child.text or '')
        elif child.tag == qn('w:noBreakHyphen'):
            parts.append('\u2011')
        elif child.tag == qn('w:softHyphen'):
            parts.append('\u00ad')
        elif child.tag in (qn('w:cr'), qn('w:br')):
            parts.append('\n')
        elif child.tag == qn('w:tab'):
            parts.append('\t')
    return ''.join(parts)


def run_refusal(run):
    """Why rebuilding this run would lose content, or None when it is safe.

    Only `w:rPr`, `w:t` and the rendering hint `w:lastRenderedPageBreak` may be
    dropped by the rebuild. Everything else is refused: line breaks and tabs
    keep their own reason, field characters stay `field`, and any other child
    (comment anchors, symbols, hyphens, carriage returns, unknown marks) is an
    inline mark that would be silently lost.
    """
    for child in run:
        tag = child.tag
        if tag in SAFE_RUN_CHILDREN:
            continue
        if tag in LINE_BREAK_RUN_CHILDREN:
            return REASON_LINE_BREAK
        if tag in FIELD_RUN_CHILDREN:
            return REASON_FIELD
        return REASON_INLINE_MARK
    return None


def bookmark_refusal(paragraph_el, runs):
    """Whether a bookmark interleaves the runs and would be left dangling.

    A bookmark that starts before the first run and ends after the last run
    still encloses every rebuilt run, so TOC headings and other whole-paragraph
    bookmarks stay editable. Any bookmark whose start is inside the run span or
    whose end is inside it would shrink to an empty or partial range.
    """
    children = list(paragraph_el)
    positions = [index for index, child in enumerate(children) if child.tag == qn('w:r')]
    if not positions:
        return False
    first, last = positions[0], positions[-1]
    for index, child in enumerate(children):
        if child.tag == qn('w:bookmarkStart') and index > first:
            return True
        if child.tag == qn('w:bookmarkEnd') and index < last:
            return True
    return False


def vertical_align(run):
    """The run's w:vertAlign value ('superscript', 'subscript') or None."""
    nodes = run.xpath('./w:rPr/w:vertAlign')
    if not nodes:
        return None
    value = nodes[0].get(qn('w:val'))
    return value if value in VERTICAL_ALIGN_VALUES else None


def _rpr_of(run):
    return run.find(qn('w:rPr'))


def _rpr_key(rpr):
    return b'' if rpr is None else etree.tostring(rpr)


def _text_node(text):
    node = OxmlElement('w:t')
    node.text = text
    node.set(qn('xml:space'), 'preserve')
    return node


def _new_run(rpr, text):
    """A new run carrying a copy of `rpr` and `text`."""
    run = OxmlElement('w:r')
    if rpr is not None:
        run.append(copy.deepcopy(rpr))
    run.append(_text_node(text))
    return run


def refusal_reason(paragraph_el):
    """A stable reason code when this paragraph cannot be edited, else None."""
    for paths, reason in REFUSE_XPATH:
        for path in paths:
            if paragraph_el.xpath(path):
                return reason
    runs = direct_runs(paragraph_el)
    if not runs:
        return REASON_EMPTY_PARAGRAPH
    if bookmark_refusal(paragraph_el, runs):
        return REASON_INLINE_MARK
    for run in runs:
        reason = run_refusal(run)
        if reason is not None:
            return reason
    if ''.join(run_text(run) for run in runs).strip() == '':
        return REASON_EMPTY_PARAGRAPH
    return None


def paragraph_text(paragraph_el):
    return ''.join(run_text(run) for run in direct_runs(paragraph_el))


def style_name(paragraph):
    try:
        return paragraph.style.name or ''
    except Exception:
        return ''


def cell_is_vertical_merge_continuation(cell):
    """True for a cell that continues a vertical merge from the cell above."""
    merged = cell._tc.xpath('./w:tcPr/w:vMerge')
    if not merged:
        return False
    value = merged[0].get(qn('w:val'))
    return value is None or value == 'continue'


def iter_blocks(doc):
    """Yield one entry per editable unit, in a stable order.

    Each entry is a dict with `id`, `kind`, coordinates (`index`, and for cells
    `table`/`row`/`column`), the paragraph element, its `Paragraph` object, and
    a refusal reason code or None.
    """
    for index, paragraph in enumerate(doc.paragraphs):
        yield {
            'id': 'p:%d' % index,
            'kind': 'paragraph',
            'index': index,
            'element': paragraph._p,
            'paragraph': paragraph,
            'reason': refusal_reason(paragraph._p),
        }
    for table_index, table in enumerate(doc.tables):
        # Iterate the stored cells, not `row.cells`: python-docx resolves a
        # vertically merged range to its first cell for every row it spans,
        # which would hide the continuation cells this editor must refuse.
        for row_index, tr in enumerate(table._tbl.tr_lst):
            for column_index, tc in enumerate(tr.tc_lst):
                cell = _Cell(tc, table)
                merged = cell_is_vertical_merge_continuation(cell)
                for cell_paragraph_index, paragraph in enumerate(cell.paragraphs):
                    yield {
                        'id': 't:%d:%d:%d:%d' % (table_index, row_index, column_index, cell_paragraph_index),
                        'kind': 'cell',
                        'index': cell_paragraph_index,
                        'table': table_index,
                        'row': row_index,
                        'column': column_index,
                        'element': paragraph._p,
                        'paragraph': paragraph,
                        'reason': REASON_MERGED_CELL if merged else refusal_reason(paragraph._p),
                    }


ALIGNMENT_NAMES = ('left', 'center', 'right', 'justify', 'distribute', 'justify-low', 'thai-justify')


def _pt(value, default=0.0):
    try:
        return round(value.pt, 2)
    except Exception:
        return default


def _alignment_name(value):
    if value is None:
        return None
    try:
        index = int(value)
    except (TypeError, ValueError):
        return None
    return ALIGNMENT_NAMES[index] if 0 <= index < len(ALIGNMENT_NAMES) else None


def _line_height(value):
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return round(float(value), 2)
    return _pt(value, 1.5)


def _paragraph_runs(paragraph):
    """Every run shown in the paragraph, including runs inside hyperlinks."""
    return [Run(element, paragraph) for element in paragraph._p.xpath('.//w:r')]


def _run_layout(run, base):
    """Display formatting of one run for the page view."""
    rpr = run._r.find(qn('w:rPr'))
    east_asia = None
    if rpr is not None:
        fonts = rpr.find(qn('w:rFonts'))
        if fonts is not None:
            east_asia = fonts.get(qn('w:eastAsia'))
    color = None
    try:
        rgb = run.font.color.rgb if run.font.color is not None else None
        if rgb is not None:
            color = '#%02X%02X%02X' % (rgb[0], rgb[1], rgb[2])
    except Exception:
        color = None
    size = run.font.size
    bold = run.font.bold
    italic = run.font.italic
    underline = run.font.underline
    strike = run.font.strike
    name = run.font.name or base.get('font')
    east_asia = east_asia or base.get('fontEastAsia')
    return {
        'text': run.text,
        'bold': bool(bold) if bold is not None else bool(base.get('bold')),
        'italic': bool(italic) if italic is not None else bool(base.get('italic')),
        'underline': bool(underline),
        'strike': bool(strike),
        'sizePt': _pt(size) if size is not None else base.get('sizePt'),
        'color': color,
        'font': name,
        'fontEastAsia': east_asia,
        'vertAlign': vertical_align(run._r),
    }


def _style_font(paragraph):
    """Font defaults inherited from the paragraph style."""
    try:
        font = paragraph.style.font
    except Exception:
        return {}
    east_asia = None
    try:
        rpr = paragraph.style.element.rPr
        if rpr is not None:
            fonts = rpr.find(qn('w:rFonts'))
            if fonts is not None:
                east_asia = fonts.get(qn('w:eastAsia'))
    except Exception:
        east_asia = None
    size = font.size
    return {
        'bold': bool(font.bold),
        'italic': bool(font.italic),
        'sizePt': None if size is None else _pt(size),
        'font': font.name,
        'fontEastAsia': east_asia,
    }


def _layout_paragraph(paragraph, entry):
    fmt = paragraph.paragraph_format
    element = paragraph._p
    style_fmt = getattr(paragraph.style, 'paragraph_format', None)
    base = _style_font(paragraph)

    def inherit(value, name, default=None):
        if value is not None:
            return value
        return getattr(style_fmt, name, default) if style_fmt is not None else default

    left = inherit(fmt.left_indent, 'left_indent')
    right = inherit(fmt.right_indent, 'right_indent')
    first = inherit(fmt.first_line_indent, 'first_line_indent')
    before = inherit(fmt.space_before, 'space_before')
    after = inherit(fmt.space_after, 'space_after')
    spacing = inherit(fmt.line_spacing, 'line_spacing')
    return {
        'kind': 'paragraph',
        'id': entry['id'],
        'reason': entry['reason'],
        'style': style_name(paragraph),
        'text': paragraph.text,
        'align': _alignment_name(paragraph.alignment),
        'indentLeftPt': _pt(left, 0),
        'indentRightPt': _pt(right, 0),
        'firstLinePt': _pt(first, 0),
        'spaceBeforePt': _pt(before, 0),
        'spaceAfterPt': _pt(after, 0),
        'lineHeight': _line_height(spacing),
        'baseFont': base,
        'drawing': bool(element.xpath('.//w:drawing | .//w:pict | .//w:object')),
        'pageBreak': bool(element.xpath('./w:pPr/w:pageBreakBefore')) or bool(element.xpath('.//w:br[@w:type="page"]')),
        'runs': [_run_layout(run, base) for run in _paragraph_runs(paragraph)],
    }


def _layout_table(table, table_index, entries):
    rows = []
    merged = False
    for tr in table._tbl.tr_lst:
        cells = []
        for tc in tr.tc_lst:
            cell = _Cell(tc, table)
            span_nodes = tc.xpath('./w:tcPr/w:gridSpan')
            span = int(span_nodes[0].get(qn('w:val'))) if span_nodes else 1
            if span > 1:
                merged = True
            vmerge_nodes = tc.xpath('./w:tcPr/w:vMerge')
            vmerge = None
            if vmerge_nodes:
                merged = True
                vmerge = vmerge_nodes[0].get(qn('w:val')) or 'continue'
            paragraphs = []
            for paragraph in cell.paragraphs:
                entry = entries.get(paragraph._p)
                if entry is not None:
                    paragraphs.append(_layout_paragraph(paragraph, entry))
            cells.append({'colSpan': span, 'vMerge': vmerge, 'paragraphs': paragraphs})
        rows.append({'cells': cells})
    return {'kind': 'table', 'id': 't:%d' % table_index, 'rows': rows, 'merged': merged}


def build_layout(doc):
    """A display model for the page view, in document order."""
    entries = {}
    for entry in iter_blocks(doc):
        entries[entry['element']] = entry
    section = doc.sections[0] if doc.sections else None
    page = {
        'widthPt': 595.3,
        'heightPt': 841.9,
        'marginTopPt': 72,
        'marginRightPt': 72,
        'marginBottomPt': 72,
        'marginLeftPt': 72,
    }
    if section is not None:
        page = {
            'widthPt': _pt(section.page_width, 595.3) or 595.3,
            'heightPt': _pt(section.page_height, 841.9) or 841.9,
            'marginTopPt': _pt(section.top_margin, 72),
            'marginRightPt': _pt(section.right_margin, 72),
            'marginBottomPt': _pt(section.bottom_margin, 72),
            'marginLeftPt': _pt(section.left_margin, 72),
        }
    items = []
    table_index = 0
    for child in doc.element.body.iterchildren():
        tag = etree.QName(child).localname
        if tag == 'p':
            entry = entries.get(child)
            if entry is not None:
                items.append(_layout_paragraph(Paragraph(child, doc), entry))
        elif tag == 'tbl':
            items.append(_layout_table(Table(child, doc), table_index, entries))
            table_index += 1
        elif tag == 'sdt':
            items.append({'kind': 'locked', 'id': 'sdt:%d' % len(items), 'reason': 'content-control', 'text': ''})
    return {'page': page, 'items': items}


def cmd_read(path):
    doc = Document(path)
    blocks = []
    editable = 0
    for entry in iter_blocks(doc):
        text = paragraph_text(entry['element'])
        block = {
            'id': entry['id'],
            'kind': entry['kind'],
            'index': entry['index'],
            'style': style_name(entry['paragraph']),
            'text': text,
            'editable': entry['reason'] is None,
            'reason': entry['reason'],
        }
        if entry['kind'] == 'cell':
            block['table'] = entry['table']
            block['row'] = entry['row']
            block['column'] = entry['column']
        blocks.append(block)
        if entry['reason'] is None:
            editable += 1
    print(json.dumps({
        'ok': True,
        'blocks': blocks,
        'stats': {'total': len(blocks), 'editable': editable, 'locked': len(blocks) - editable},
        'layout': build_layout(doc),
    }, ensure_ascii=False))


def _anchor_run(spans, position, runs):
    """The run whose formatting an insertion at `position` should inherit."""
    previous = runs[0]
    for start, end, run in spans:
        if start <= position < end:
            return run
        if end <= position:
            previous = run
    return previous


def apply_edit(paragraph_el, text):
    """Rewrite the paragraph text while keeping every run's own formatting.

    The new text is mapped onto the old runs with a character diff: unchanged
    stretches stay in their original runs, inserted or replaced text takes the
    formatting of the run at that position, and adjacent runs with identical
    formatting are joined again. A paragraph with several fonts therefore keeps
    all of them, instead of being flattened to one font.
    """
    runs = direct_runs(paragraph_el)
    if not runs:
        raise Refused('empty paragraph')
    if text == '':
        base = [run for run in runs if vertical_align(run) is None]
        rpr = _rpr_of((base or runs)[0])
        anchor = runs[0]
        anchor.addprevious(_new_run(rpr, ''))
        for run in runs:
            paragraph_el.remove(run)
        return

    old_text = ''.join(run_text(run) for run in runs)
    spans = []
    cursor = 0
    for run in runs:
        length = len(run_text(run))
        spans.append((cursor, cursor + length, run))
        cursor += length

    pieces = []
    matcher = difflib.SequenceMatcher(a=old_text, b=text, autojunk=False)
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == 'equal':
            for start, end, run in spans:
                lo, hi = max(i1, start), min(i2, end)
                if lo >= hi:
                    continue
                piece = text[j1 + (lo - i1): j1 + (hi - i1)]
                pieces.append((piece, _rpr_of(run)))
        elif tag in ('insert', 'replace'):
            pieces.append((text[j1:j2], _rpr_of(_anchor_run(spans, i1, runs))))

    rebuilt = []
    for piece, rpr in pieces:
        if not piece:
            continue
        key = _rpr_key(rpr)
        if rebuilt and rebuilt[-1][1] == key:
            rebuilt[-1][0] += piece
        else:
            rebuilt.append([piece, key, rpr])
    if not rebuilt:
        raise Refused('empty text is not supported; delete the paragraph in Word')
    if ''.join(piece for piece, _, _ in rebuilt) != text:
        raise Refused('the edit could not be mapped onto the existing runs')

    anchor = runs[0]
    for piece, _, rpr in rebuilt:
        anchor.addprevious(_new_run(rpr, piece))
    for run in runs:
        paragraph_el.remove(run)


def error_payload(code, message):
    return {'ok': False, 'error': {'code': code, 'message': message}}


def _apply_edits(doc, edits):
    """Apply the accepted edits to a loaded document.

    Returns (applied, changed, error, exit_code); `error` is (code, message)
    when one edit cannot be applied.
    """
    index = {}
    for entry in iter_blocks(doc):
        index[entry['id']] = entry
    applied = []
    changed = []
    for edit in edits:
        if not isinstance(edit, dict):
            continue
        block_id = edit.get('id')
        text = edit.get('text')
        if not isinstance(block_id, str) or not isinstance(text, str):
            continue
        if any(ord(character) < 32 or ord(character) == 127 for character in text):
            return None, None, (
                'control-character',
                'edits cannot contain line breaks, tabs or control characters',
            ), 4
        if block_id not in index:
            return None, None, ('stale-block', 'block %s is no longer in this document' % block_id), 3
        entry = index[block_id]
        if entry['reason'] is not None:
            return None, None, ('refused', 'block %s is read-only: %s' % (block_id, entry['reason'])), 4
        before = paragraph_text(entry['element'])
        if before == text:
            continue
        try:
            apply_edit(entry['element'], text)
        except Refused as error:
            return None, None, (getattr(error, 'code', 'refused'), str(error)), 4
        applied.append(block_id)
        changed.append({'id': block_id, 'before': before, 'after': text})
    return applied, changed, None, 0


def _write_atomic(doc, path):
    """Write through a temporary file, naming the stage that failed."""
    directory = os.path.dirname(os.path.abspath(path))
    try:
        handle, temporary = tempfile.mkstemp(suffix='.docx', prefix='.dsh-docx-', dir=directory)
    except OSError as error:
        raise WriteFailure(
            'write-denied',
            'cannot create a temporary file in %s: %s' % (directory, error),
        ) from error
    os.close(handle)
    try:
        try:
            doc.save(temporary)
        except OSError as error:
            raise WriteFailure(
                'write-denied',
                'cannot write the temporary file in %s: %s' % (directory, error),
            ) from error
        try:
            os.replace(temporary, path)
        except PermissionError as error:
            raise WriteFailure(
                'file-locked',
                'the document is open in another program (Word/WPS) and cannot be replaced',
            ) from error
        except OSError as error:
            raise WriteFailure(
                'write-failed',
                'cannot replace the document: %s' % error,
            ) from error
    finally:
        try:
            if os.path.exists(temporary):
                os.unlink(temporary)
        except OSError:
            pass


def cmd_save(path):
    payload = json.loads(sys.stdin.buffer.read().decode('utf-8-sig'))
    edits = payload.get('edits')
    if not isinstance(edits, list) or not edits:
        print(json.dumps(error_payload('bad-request', 'no edits')))
        return 2
    doc = Document(path)
    applied, changed, error, code = _apply_edits(doc, edits)
    if error is not None:
        print(json.dumps(error_payload(*error)))
        return code
    if not applied:
        print(json.dumps({'ok': True, 'applied': [], 'changed': []}, ensure_ascii=False))
        return 0
    try:
        _write_atomic(doc, path)
    except WriteFailure as error:
        print(json.dumps(error_payload(error.code, str(error))))
        return 5 if error.code == 'file-locked' else 4
    print(json.dumps({'ok': True, 'applied': applied, 'changed': changed}, ensure_ascii=False))
    return 0


def cmd_save_as(source_path):
    """Write the edited document to a new file, leaving the source untouched."""
    payload = json.loads(sys.stdin.buffer.read().decode('utf-8-sig'))
    target = payload.get('target')
    edits = payload.get('edits')
    if not isinstance(target, str) or target == '':
        print(json.dumps(error_payload('bad-request', 'no target path')))
        return 2
    if not isinstance(edits, list):
        print(json.dumps(error_payload('bad-request', 'no edits')))
        return 2
    if os.path.normcase(os.path.abspath(target)) == os.path.normcase(os.path.abspath(source_path)):
        print(json.dumps(error_payload('same-path', 'the save-as target is the source document')))
        return 2
    if os.path.exists(target) and payload.get('overwrite') is not True:
        print(json.dumps(error_payload('target-exists', 'the target file already exists')))
        return 6
    if not os.path.isdir(os.path.dirname(os.path.abspath(target))):
        print(json.dumps(error_payload('target-missing', 'the target directory does not exist')))
        return 2
    doc = Document(source_path)
    applied, changed, error, code = _apply_edits(doc, edits)
    if error is not None:
        print(json.dumps(error_payload(*error)))
        return code
    try:
        _write_atomic(doc, target)
    except WriteFailure as error:
        message = error.code == 'file-locked' and (
            'the target file is open in another program (Word/WPS) and cannot be written'
        ) or str(error)
        print(json.dumps(error_payload(error.code, message)))
        return 5 if error.code == 'file-locked' else 4
    print(json.dumps({'ok': True, 'target': target, 'applied': applied, 'changed': changed}, ensure_ascii=False))
    return 0


def main(argv):
    if len(argv) < 3:
        print(json.dumps(error_payload('usage', 'read|save <path>')))
        return 1
    command, path = argv[1], argv[2]
    if not os.path.isfile(path):
        print(json.dumps(error_payload('not-found', 'no such file')))
        return 1
    if command == 'read':
        cmd_read(path)
        return 0
    if command == 'save':
        return cmd_save(path)
    if command == 'save-as':
        return cmd_save_as(path)
    print(json.dumps(error_payload('usage', 'unknown command ' + command)))
    return 1


if __name__ == '__main__':
    try:
        sys.exit(main(sys.argv))
    except Exception as error:  # keep the Host's contract: JSON on stdout
        print(json.dumps({
            'ok': False,
            'error': {'code': 'python-error', 'message': '%s: %s' % (type(error).__name__, error)},
        }, ensure_ascii=False))
        sys.exit(1)
