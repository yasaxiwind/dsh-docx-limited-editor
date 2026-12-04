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
that also passed the read rules: one run keeps its formatting, the other runs
of that paragraph are removed. Paragraph styles, numbering, images, headers,
footers, footnotes and tracked changes are never rewritten.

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
from docx.table import _Cell

# Stable reason codes; the client owns their localized text.
REASON_TRACKED_CHANGES = 'tracked-changes'
REASON_FIELD = 'field'
REASON_DRAWING = 'drawing'
REASON_CONTENT_CONTROL = 'content-control'
REASON_HYPERLINK = 'hyperlink'
REASON_MIXED_FORMATTING = 'mixed-formatting'
REASON_LINE_BREAK = 'line-break'
REASON_EMPTY_PARAGRAPH = 'empty-paragraph'
REASON_MERGED_CELL = 'merged-cell'
REASON_NOTE_REFERENCE = 'note-reference'

# XPath groups, checked in order; the first match names the reason.
REFUSE_XPATH = (
    (('.//w:ins', './/w:del', './/w:moveFrom', './/w:moveTo', './/w:rPrChange'), REASON_TRACKED_CHANGES),
    (('.//w:fldSimple', './/w:instrText'), REASON_FIELD),
    (('.//w:footnoteReference', './/w:endnoteReference'), REASON_NOTE_REFERENCE),
    (('.//w:drawing', './/w:pict', './/w:object'), REASON_DRAWING),
    (('.//w:sdt',), REASON_CONTENT_CONTROL),
    (('.//w:hyperlink',), REASON_HYPERLINK),
)


class Refused(Exception):
    """The block cannot be edited, or the edit would destroy formatting."""

    def __init__(self, message, code='refused'):
        super().__init__(message)
        self.code = code


VERTICAL_ALIGN_VALUES = ('superscript', 'subscript')


def direct_runs(paragraph_el):
    """The paragraph's own runs, ignoring runs inside hyperlinks or fields."""
    return [child for child in paragraph_el if child.tag == qn('w:r')]


def run_text(run):
    return ''.join(node.text or '' for node in run.xpath('./w:t'))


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
    for run in runs:
        if run.xpath('.//w:br') or run.xpath('.//w:tab'):
            return REASON_LINE_BREAK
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
    """Write the document through a temporary file in the same directory."""
    directory = os.path.dirname(os.path.abspath(path))
    handle, temporary = tempfile.mkstemp(suffix='.docx', prefix='.dsh-docx-', dir=directory)
    os.close(handle)
    try:
        doc.save(temporary)
        os.replace(temporary, path)
    except PermissionError:
        try:
            os.unlink(temporary)
        except OSError:
            pass
        raise
    except Exception:
        try:
            os.unlink(temporary)
        except OSError:
            pass
        raise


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
    except PermissionError:
        print(json.dumps(error_payload(
            'file-locked',
            'the document is open in another program (Word/WPS) and cannot be replaced',
        )))
        return 5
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
    except PermissionError:
        print(json.dumps(error_payload(
            'file-locked',
            'the target file is open in another program (Word/WPS) and cannot be written',
        )))
        return 5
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
