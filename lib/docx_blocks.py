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

import json
import os
import sys
import tempfile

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

# XPath groups, checked in order; the first match names the reason.
REFUSE_XPATH = (
    (('.//w:ins', './/w:del', './/w:moveFrom', './/w:moveTo'), REASON_TRACKED_CHANGES),
    (('.//w:fldSimple', './/w:instrText'), REASON_FIELD),
    (('.//w:drawing', './/w:pict', './/w:object'), REASON_DRAWING),
    (('.//w:sdt',), REASON_CONTENT_CONTROL),
    (('.//w:hyperlink',), REASON_HYPERLINK),
)


class Refused(Exception):
    """The block is not editable under the restricted rules."""


def rpr_signature(run):
    """Formatting identity of one run; equal signatures mean one uniform look."""
    rpr = run.find(qn('w:rPr'))
    return '' if rpr is None else str(rpr.xml)


def direct_runs(paragraph_el):
    """The paragraph's own runs, ignoring runs inside hyperlinks or fields."""
    return [child for child in paragraph_el if child.tag == qn('w:r')]


def run_text(run):
    return ''.join(node.text or '' for node in run.xpath('./w:t'))


def refusal_reason(paragraph_el):
    """A stable reason code when this paragraph cannot be edited, else None."""
    for paths, reason in REFUSE_XPATH:
        for path in paths:
            if paragraph_el.xpath(path):
                return reason
    runs = direct_runs(paragraph_el)
    if not runs:
        return REASON_EMPTY_PARAGRAPH
    if len({rpr_signature(run) for run in runs}) > 1:
        return REASON_MIXED_FORMATTING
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


def apply_edit(paragraph_el, text):
    runs = direct_runs(paragraph_el)
    if not runs:
        raise Refused('empty paragraph')
    first = runs[0]
    for node in first.xpath('./w:t'):
        first.remove(node)
    node = OxmlElement('w:t')
    node.text = text
    node.set(qn('xml:space'), 'preserve')
    rpr = first.find(qn('w:rPr'))
    if rpr is not None:
        rpr.addnext(node)
    else:
        first.insert(0, node)
    for run in runs[1:]:
        run.getparent().remove(run)


def error_payload(code, message):
    return {'ok': False, 'error': {'code': code, 'message': message}}


def cmd_save(path):
    payload = json.loads(sys.stdin.buffer.read().decode('utf-8-sig'))
    edits = payload.get('edits')
    if not isinstance(edits, list) or not edits:
        print(json.dumps(error_payload('bad-request', 'no edits')))
        return 2
    doc = Document(path)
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
            print(json.dumps(error_payload('stale-block', 'block %s is no longer in this document' % block_id)))
            return 3
        entry = index[block_id]
        if entry['reason'] is not None:
            print(json.dumps(error_payload('refused', 'block %s is read-only: %s' % (block_id, entry['reason']))))
            return 4
        before = paragraph_text(entry['element'])
        if before == text:
            continue
        try:
            apply_edit(entry['element'], text)
        except Refused as error:
            print(json.dumps(error_payload('refused', str(error))))
            return 4
        applied.append(block_id)
        changed.append({'id': block_id, 'before': before, 'after': text})

    if not applied:
        print(json.dumps({'ok': True, 'applied': [], 'changed': []}, ensure_ascii=False))
        return 0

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
        print(json.dumps(error_payload(
            'file-locked',
            'the document is open in another program (Word/WPS) and cannot be replaced',
        )))
        return 5
    except Exception:
        try:
            os.unlink(temporary)
        except OSError:
            pass
        raise
    print(json.dumps({'ok': True, 'applied': applied, 'changed': changed}, ensure_ascii=False))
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
