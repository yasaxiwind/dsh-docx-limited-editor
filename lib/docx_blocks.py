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
import json
import os
import re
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


# Run properties that describe proofing metadata or a vertical shift rather
# than a conflicting look. Word writes proofing metadata per run when a
# paragraph mixes Chinese and English; superscript/subscript runs are usually
# citation markers ("[1]") that are preserved separately when the text is
# rewritten.
NON_VISUAL_RPR = frozenset((
    qn('w:lang'), qn('w:noProof'), qn('w:rPrChange'), qn('w:vertAlign'),
))

VERTICAL_ALIGN_VALUES = ('superscript', 'subscript')


def _canonical(element):
    """Stable text for one rPr child, independent of serialization details."""
    parts = [etree.QName(element).localname]
    for name in sorted(element.attrib):
        parts.append('%s=%s' % (etree.QName(name).localname, element.get(name)))
    for child in element:
        parts.append(_canonical(child))
    return '(' + ' '.join(parts) + ')'


def _visual_parts(run):
    """Split one run's properties into (visual signature, font attributes).

    Font attributes are compared separately because a Chinese/English paragraph
    normally carries its Latin font on one run and its East Asian font on
    another; together they describe one uniform look.
    """
    rpr = run.find(qn('w:rPr'))
    parts = []
    fonts = {}
    if rpr is not None:
        for child in rpr:
            if child.tag in NON_VISUAL_RPR:
                continue
            if child.tag == qn('w:rFonts'):
                for name, value in child.attrib.items():
                    fonts[etree.QName(name).localname] = value
                continue
            parts.append(_canonical(child))
    return tuple(sorted(parts)), fonts


def rpr_signature(run):
    """Comparable visual identity of one run (language metadata excluded)."""
    parts, fonts = _visual_parts(run)
    rendered_fonts = ';'.join('%s=%s' % item for item in sorted(fonts.items()))
    return '%s|fonts:%s' % ('|'.join(parts), rendered_fonts)


def merged_fonts(runs):
    """Font attributes shared by the runs, or None when two runs disagree.

    A missing attribute is not a conflict: the other run simply states the font
    for a script it owns (Latin on one run, East Asian on the other).
    """
    merged = {}
    for run in runs:
        _, fonts = _visual_parts(run)
        for name, value in fonts.items():
            if name in merged and merged[name] != value:
                return None
            merged[name] = value
    return merged


def formatting_is_uniform(runs):
    """True when the runs differ only in proofing metadata or complementary fonts."""
    signatures = {_visual_parts(run)[0] for run in runs}
    if len(signatures) > 1:
        return False
    return merged_fonts(runs) is not None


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


def special_runs(runs):
    """Runs that carry superscript/subscript text and must keep their formatting."""
    return [run for run in runs if vertical_align(run) is not None]


def refusal_reason(paragraph_el):
    """A stable reason code when this paragraph cannot be edited, else None."""
    for paths, reason in REFUSE_XPATH:
        for path in paths:
            if paragraph_el.xpath(path):
                return reason
    runs = direct_runs(paragraph_el)
    if not runs:
        return REASON_EMPTY_PARAGRAPH
    if not formatting_is_uniform(runs):
        return REASON_MIXED_FORMATTING
    for run in special_runs(runs):
        if run_text(run) == '':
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


def _merge_fonts_into(rpr, fonts):
    """Write the merged rFonts attributes onto one rPr, keeping schema order."""
    rfonts = rpr.find(qn('w:rFonts'))
    if rfonts is None:
        rfonts = OxmlElement('w:rFonts')
        style = rpr.find(qn('w:rStyle'))
        if style is not None:
            style.addnext(rfonts)
        else:
            rpr.insert(0, rfonts)
    for name, value in fonts.items():
        rfonts.set(qn('w:' + name), value)


def _text_node(text):
    node = OxmlElement('w:t')
    node.text = text
    node.set(qn('xml:space'), 'preserve')
    return node


def _new_run(rpr, fonts, text):
    """A new run carrying a copy of `rpr` with the merged font attributes."""
    run = OxmlElement('w:r')
    copied = copy.deepcopy(rpr) if rpr is not None else OxmlElement('w:rPr')
    if fonts:
        _merge_fonts_into(copied, fonts)
    if len(copied) > 0:
        run.append(copied)
    run.append(_text_node(text))
    return run


def _marker_run(run, text):
    """A copy of a superscript/subscript run whose text is `text`."""
    clone = copy.deepcopy(run)
    for node in clone.xpath('./w:t'):
        clone.remove(node)
    clone.append(_text_node(text))
    return clone


def _whole_marker(text, start, token):
    """Reject a token glued to ASCII letters/digits, e.g. '[1]' inside '[10]'."""
    end = start + len(token)
    before = text[start - 1] if start > 0 else ''
    after = text[end] if end < len(text) else ''
    return not (before and re.match(r'[0-9A-Za-z]', before)) and not (after and re.match(r'[0-9A-Za-z]', after))


def apply_edit(paragraph_el, text):
    runs = direct_runs(paragraph_el)
    if not runs:
        raise Refused('empty paragraph')
    markers = special_runs(runs)
    if not markers:
        fonts = merged_fonts(runs)
        if fonts is None:
            raise Refused('conflicting run fonts')
        first = runs[0]
        rpr = first.find(qn('w:rPr'))
        if rpr is None:
            rpr = OxmlElement('w:rPr')
            first.insert(0, rpr)
        if fonts:
            _merge_fonts_into(rpr, fonts)
        for node in first.xpath('./w:t'):
            first.remove(node)
        first.append(_text_node(text))
        for run in runs[1:]:
            run.getparent().remove(run)
        return

    base_runs = [run for run in runs if vertical_align(run) is None]
    fonts = merged_fonts(base_runs or runs)
    if fonts is None:
        raise Refused('conflicting run fonts')
    base_rpr = (base_runs or runs)[0].find(qn('w:rPr'))

    rebuilt = []
    cursor = 0
    for marker in markers:
        token = run_text(marker)
        if token == '':
            raise Refused('a superscript marker has no text', 'superscript-changed')
        index = text.find(token, cursor)
        if index < 0 or not _whole_marker(text, index, token):
            raise Refused('the superscript marker %r was changed' % token, 'superscript-changed')
        if index > cursor:
            rebuilt.append(_new_run(base_rpr, fonts, text[cursor:index]))
        rebuilt.append(_marker_run(marker, token))
        cursor = index + len(token)
    if cursor < len(text):
        rebuilt.append(_new_run(base_rpr, fonts, text[cursor:]))
    if ''.join(run_text(run) for run in rebuilt) != text:
        raise Refused('the superscript markers could not be preserved', 'superscript-changed')

    anchor = runs[0]
    for run in rebuilt:
        anchor.addprevious(run)
    for run in runs:
        paragraph_el.remove(run)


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
            print(json.dumps(error_payload(getattr(error, 'code', 'refused'), str(error))))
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
