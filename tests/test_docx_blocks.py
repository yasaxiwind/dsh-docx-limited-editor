"""Contract tests for lib/docx_blocks.py, exercised through its CLI surface."""

import json
import os
import stat
import sys
from pathlib import Path

import pytest
from docx import Document
from docx.shared import Pt

from conftest import (
    PLUGIN_ROOT,
    add_content_control,
    add_hyperlink,
    add_simple_field,
    add_tracked_insert,
    block_by_id,
    paragraph_texts,
    run_cli,
    save_edits,
)

sys.path.insert(0, str(PLUGIN_ROOT / 'lib'))
import docx_blocks  # noqa: E402  (path is set up above)


# ---------------------------------------------------------------- module level

def test_reason_codes_are_stable_constants():
    assert docx_blocks.REASON_TRACKED_CHANGES == 'tracked-changes'
    assert docx_blocks.REASON_FIELD == 'field'
    assert docx_blocks.REASON_DRAWING == 'drawing'
    assert docx_blocks.REASON_CONTENT_CONTROL == 'content-control'
    assert docx_blocks.REASON_HYPERLINK == 'hyperlink'
    assert docx_blocks.REASON_MIXED_FORMATTING == 'mixed-formatting'
    assert docx_blocks.REASON_LINE_BREAK == 'line-break'
    assert docx_blocks.REASON_EMPTY_PARAGRAPH == 'empty-paragraph'
    assert docx_blocks.REASON_MERGED_CELL == 'merged-cell'


# ---------------------------------------------------------------------- read

def test_read_classifies_paragraphs_and_cells(sample_doc):
    code, payload = run_cli('read', sample_doc)
    assert code == 0 and payload['ok'] is True
    assert payload['stats'] == {'total': 10, 'editable': 8, 'locked': 2}

    heading = block_by_id(payload, 'p:0')
    assert heading['kind'] == 'paragraph'
    assert heading['index'] == 0
    assert heading['style'] == 'Heading 1'
    assert heading['text'] == 'Quarterly report'
    assert heading['editable'] is True and heading['reason'] is None

    cell = block_by_id(payload, 't:0:1:1:0')
    assert cell['kind'] == 'cell'
    assert (cell['table'], cell['row'], cell['column'], cell['index']) == (0, 1, 1, 0)
    assert cell['text'] == '12000'
    assert cell['editable'] is True


def test_read_marks_mixed_formatting_and_empty_paragraphs_locked(sample_doc):
    _, payload = run_cli('read', sample_doc)
    assert block_by_id(payload, 'p:2')['reason'] == 'mixed-formatting'
    assert block_by_id(payload, 'p:3')['reason'] == 'empty-paragraph'
    assert block_by_id(payload, 'p:2')['editable'] is False


def test_read_does_not_modify_the_file(sample_doc):
    before = sample_doc.read_bytes()
    run_cli('read', sample_doc)
    assert sample_doc.read_bytes() == before


def test_read_reports_hyperlink_as_locked(tmp_path):
    path = tmp_path / 'hyperlink.docx'
    doc = Document()
    paragraph = doc.add_paragraph('Read ')
    add_hyperlink(paragraph)
    doc.save(str(path))

    _, payload = run_cli('read', path)
    assert block_by_id(payload, 'p:0')['reason'] == 'hyperlink'


def test_read_reports_tracked_changes_as_locked(tmp_path):
    path = tmp_path / 'tracked.docx'
    doc = Document()
    paragraph = doc.add_paragraph('Draft ')
    add_tracked_insert(paragraph)
    doc.save(str(path))

    _, payload = run_cli('read', path)
    assert block_by_id(payload, 'p:0')['reason'] == 'tracked-changes'


def test_read_reports_field_as_locked(tmp_path):
    path = tmp_path / 'field.docx'
    doc = Document()
    paragraph = doc.add_paragraph('Page ')
    add_simple_field(paragraph)
    doc.save(str(path))

    _, payload = run_cli('read', path)
    assert block_by_id(payload, 'p:0')['reason'] == 'field'


def test_read_reports_content_control_as_locked(tmp_path):
    path = tmp_path / 'sdt.docx'
    doc = Document()
    paragraph = doc.add_paragraph('Before ')
    add_content_control(paragraph)
    doc.save(str(path))

    _, payload = run_cli('read', path)
    assert block_by_id(payload, 'p:0')['reason'] == 'content-control'


def test_read_reports_drawing_as_locked(tmp_path):
    from conftest import PNG_BYTES

    image = tmp_path / 'pixel.png'
    image.write_bytes(PNG_BYTES)
    path = tmp_path / 'image.docx'
    doc = Document()
    doc.add_picture(str(image))
    doc.save(str(path))

    _, payload = run_cli('read', path)
    assert block_by_id(payload, 'p:0')['reason'] == 'drawing'


def test_read_reports_merged_cell_continuation_as_locked(tmp_path):
    path = tmp_path / 'merged.docx'
    doc = Document()
    table = doc.add_table(rows=2, cols=1)
    table.cell(0, 0).text = 'Top'
    table.cell(1, 0).text = 'Bottom'
    table.cell(0, 0).merge(table.cell(1, 0))
    doc.save(str(path))

    _, payload = run_cli('read', path)
    reasons = {block['id']: block['reason'] for block in payload['blocks']}
    assert reasons['t:0:0:0:0'] is None
    assert reasons['t:0:1:0:0'] == 'merged-cell'


def test_read_reports_line_break_as_locked(tmp_path):
    path = tmp_path / 'break.docx'
    doc = Document()
    paragraph = doc.add_paragraph('line one')
    paragraph.add_run().add_break()
    paragraph.add_run('line two')
    doc.save(str(path))

    _, payload = run_cli('read', path)
    assert block_by_id(payload, 'p:0')['reason'] == 'line-break'


def test_read_handles_empty_document(empty_doc):
    code, payload = run_cli('read', empty_doc)
    assert code == 0
    assert payload['blocks'] == []
    assert payload['stats'] == {'total': 0, 'editable': 0, 'locked': 0}


# ---------------------------------------------------------------------- save

def test_save_applies_text_and_keeps_style_and_run_formatting(sample_doc):
    code, before = run_cli('read', sample_doc)
    assert code == 0

    code, result = save_edits(sample_doc, [
        {'id': 'p:0', 'text': 'Quarterly report 2026Q4'},
        {'id': 'p:5', 'text': 'Budget execution is 88.5%.'},
        {'id': 't:0:1:1:0', 'text': '13500'},
    ])
    assert code == 0 and result['ok'] is True
    assert sorted(result['applied']) == ['p:0', 'p:5', 't:0:1:1:0']
    assert [entry['id'] for entry in result['changed']] == ['p:0', 'p:5', 't:0:1:1:0']
    assert result['changed'][0]['before'] == 'Quarterly report'
    assert result['changed'][0]['after'] == 'Quarterly report 2026Q4'

    doc = Document(str(sample_doc))
    assert doc.paragraphs[0].text == 'Quarterly report 2026Q4'
    assert doc.paragraphs[0].style.name == 'Heading 1'
    assert doc.paragraphs[5].text == 'Budget execution is 88.5%.'
    assert doc.tables[0].rows[1].cells[1].text == '13500'
    # The mixed-format paragraph keeps its two differently formatted runs.
    assert [run.bold for run in doc.paragraphs[2].runs] == [True, None]


def test_save_preserves_paragraph_run_formatting(sample_doc):
    """A uniform paragraph keeps the first run's formatting when its text changes."""
    path = sample_doc
    doc = Document(str(path))
    target = doc.add_paragraph()
    run = target.add_run('styled text')
    run.font.size = Pt(15)
    doc.save(str(path))

    _, payload = run_cli('read', path)
    target_block = block_by_id(payload, 'p:6')
    assert target_block['editable'] is True

    code, result = save_edits(path, [{'id': target_block['id'], 'text': 'replaced text'}])
    assert code == 0 and result['applied'] == [target_block['id']]

    doc = Document(str(path))
    assert doc.paragraphs[-1].text == 'replaced text'
    assert doc.paragraphs[-1].runs[0].font.size == Pt(15)


def test_save_refuses_locked_block_and_leaves_file_unchanged(sample_doc):
    before = sample_doc.read_bytes()
    code, result = save_edits(sample_doc, [{'id': 'p:2', 'text': 'try to edit'}])
    assert code == 4
    assert result['ok'] is False
    assert result['error']['code'] == 'refused'
    assert 'mixed-formatting' in result['error']['message']
    assert sample_doc.read_bytes() == before


def test_save_rejects_unknown_block(sample_doc):
    code, result = save_edits(sample_doc, [{'id': 'p:999', 'text': 'x'}])
    assert code == 3
    assert result['error']['code'] == 'stale-block'


def test_save_without_edits_is_rejected(sample_doc):
    code, result = run_cli('save', sample_doc, json.dumps({'edits': []}))
    assert code == 2
    assert result['error']['code'] == 'bad-request'


def test_save_with_no_actual_change_reports_nothing(sample_doc):
    before = sample_doc.read_bytes()
    code, result = save_edits(sample_doc, [{'id': 'p:1', 'text': 'Revenue reached 42 million.'}])
    assert code == 0
    assert result == {'ok': True, 'applied': [], 'changed': []}
    assert sample_doc.read_bytes() == before


def test_save_accepts_utf8_bom_on_stdin(sample_doc):
    payload = json.dumps({'edits': [{'id': 'p:1', 'text': 'Revenue reached 43 million.'}]})
    code, result = run_cli('save', sample_doc, '\ufeff' + payload)
    assert code == 0 and result['applied'] == ['p:1']
    assert paragraph_texts(sample_doc)[1] == 'Revenue reached 43 million.'


def test_save_leaves_no_temporary_files(sample_doc):
    save_edits(sample_doc, [{'id': 'p:1', 'text': 'Revenue reached 44 million.'}])
    leftovers = [name for name in os.listdir(sample_doc.parent) if name.startswith('.dsh-docx-')]
    assert leftovers == []


def test_save_replaces_paragraph_with_single_uniform_run(tmp_path):
    path = tmp_path / 'uniform.docx'
    doc = Document()
    paragraph = doc.add_paragraph()
    first = paragraph.add_run('alpha')
    second = paragraph.add_run('beta')
    assert first.text == 'alpha' and second.text == 'beta'
    doc.save(str(path))

    code, result = save_edits(path, [{'id': 'p:0', 'text': 'merged text'}])
    assert code == 0 and result['applied'] == ['p:0']

    doc = Document(str(path))
    assert doc.paragraphs[0].text == 'merged text'
    assert len(doc.paragraphs[0].runs) == 1


@pytest.mark.skipif(sys.platform != 'win32', reason='read-only replacement fails on Windows only')
def test_save_reports_locked_file(sample_doc):
    original_mode = os.stat(sample_doc).st_mode
    os.chmod(sample_doc, stat.S_IREAD)
    try:
        code, result = save_edits(sample_doc, [{'id': 'p:1', 'text': 'should not apply'}])
    finally:
        os.chmod(sample_doc, original_mode)
    assert code == 5
    assert result['error']['code'] == 'file-locked'


# ------------------------------------------------------------------- argument

def test_unknown_command_reports_usage(sample_doc):
    code, result = run_cli('frobnicate', sample_doc)
    assert code == 1
    assert result['error']['code'] == 'usage'


def test_missing_file_reports_not_found(tmp_path):
    code, result = run_cli('read', tmp_path / 'nope.docx')
    assert code == 1
    assert result['error']['code'] == 'not-found'


def test_corrupt_document_reports_python_error(tmp_path):
    path = tmp_path / 'broken.docx'
    path.write_bytes(b'not a zip archive')
    code, result = run_cli('read', path)
    assert code == 1
    assert result['error']['code'] == 'python-error'
