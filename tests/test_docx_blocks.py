"""Contract tests for lib/docx_blocks.py, exercised through its CLI surface."""

import json
import os
import stat
import sys
import zipfile
from pathlib import Path

import pytest
from docx import Document
from docx.shared import Pt, RGBColor

from conftest import (
    PLUGIN_ROOT,
    add_bookmark_end,
    add_bookmark_start,
    add_comment_reference,
    add_content_control,
    add_footnote_reference,
    add_hyperlink,
    add_run_child,
    add_run_fonts,
    add_run_language,
    add_run_last_rendered_page_break,
    add_run_no_proof,
    add_run_superscript,
    add_simple_field,
    add_smart_tag,
    add_tracked_formatting,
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
    assert docx_blocks.REASON_INLINE_MARK == 'inline-mark'
    assert docx_blocks.REASON_LINE_BREAK == 'line-break'
    assert docx_blocks.REASON_EMPTY_PARAGRAPH == 'empty-paragraph'
    assert docx_blocks.REASON_MERGED_CELL == 'merged-cell'


# ---------------------------------------------------------------------- read

def test_read_classifies_paragraphs_and_cells(sample_doc):
    code, payload = run_cli('read', sample_doc)
    assert code == 0 and payload['ok'] is True
    assert payload['stats'] == {'total': 10, 'editable': 9, 'locked': 1}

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


def test_read_keeps_mixed_formatting_editable(sample_doc):
    """Bold and normal runs in one paragraph are editable now: the diff keeps both."""
    _, payload = run_cli('read', sample_doc)
    mixed = block_by_id(payload, 'p:2')
    assert mixed['editable'] is True
    assert mixed['reason'] is None
    assert block_by_id(payload, 'p:3')['reason'] == 'empty-paragraph'


def test_read_does_not_modify_the_file(sample_doc):
    before = sample_doc.read_bytes()
    run_cli('read', sample_doc)
    assert sample_doc.read_bytes() == before


def test_read_includes_page_layout(sample_doc):
    code, payload = run_cli('read', sample_doc)
    assert code == 0
    layout = payload['layout']
    assert layout['page']['widthPt'] > 0
    items = layout['items']
    assert items[0]['id'] == 'p:0'
    assert items[0]['kind'] == 'paragraph'
    assert items[0]['style'] == 'Heading 1'
    assert items[0]['runs'][0]['bold'] is True

    table = next(item for item in items if item['kind'] == 'table')
    cell_ids = [paragraph['id'] for row in table['rows'] for cell in row['cells'] for paragraph in cell['paragraphs']]
    assert 't:0:1:1:0' in cell_ids


def test_layout_keeps_run_formatting(tmp_path):
    path = tmp_path / 'layout.docx'
    doc = Document()
    paragraph = doc.add_paragraph()
    paragraph.alignment = 1  # center
    formatted = paragraph.add_run('居中加粗')
    formatted.bold = True
    formatted.font.size = Pt(16)
    formatted.font.name = '宋体'
    formatted.font.color.rgb = RGBColor(0xC0, 0x39, 0x2B)
    marker = paragraph.add_run('[1]')
    marker.font.superscript = True
    doc.save(str(path))

    code, payload = run_cli('read', path)
    assert code == 0
    item = payload['layout']['items'][0]
    assert item['align'] == 'center'
    runs = item['runs']
    assert runs[0]['text'] == '居中加粗'
    assert runs[0]['bold'] is True
    assert runs[0]['sizePt'] == 16.0
    assert runs[0]['font'] == '宋体'
    assert runs[0]['color'] == '#C0392B'
    assert runs[1]['vertAlign'] == 'superscript'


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


def test_read_refuses_inline_comment_reference(tmp_path):
    path = tmp_path / 'comment.docx'
    doc = Document()
    paragraph = doc.add_paragraph('Review this text')
    add_comment_reference(paragraph)
    doc.save(str(path))

    _, payload = run_cli('read', path)
    block = block_by_id(payload, 'p:0')
    assert block['editable'] is False
    assert block['reason'] == 'inline-mark'


def test_read_refuses_mid_paragraph_bookmark(tmp_path):
    path = tmp_path / 'bookmark.docx'
    doc = Document()
    paragraph = doc.add_paragraph()
    paragraph.add_run('Hello ')
    add_bookmark_start(paragraph)
    paragraph.add_run('World')
    add_bookmark_end(paragraph)
    doc.save(str(path))

    _, payload = run_cli('read', path)
    assert block_by_id(payload, 'p:0')['reason'] == 'inline-mark'


def test_read_keeps_bookmark_that_encloses_the_paragraph(tmp_path):
    path = tmp_path / 'bookmark-whole.docx'
    doc = Document()
    paragraph = doc.add_paragraph()
    add_bookmark_start(paragraph)
    paragraph.add_run('Hello')
    add_bookmark_end(paragraph)
    doc.save(str(path))

    _, payload = run_cli('read', path)
    assert block_by_id(payload, 'p:0')['editable'] is True

    code, result = save_edits(path, [{'id': 'p:0', 'text': 'Hello world'}])
    assert code == 0 and result['ok'] is True

    with zipfile.ZipFile(str(path)) as archive:
        body = archive.read('word/document.xml').decode('utf-8')
    start = body.index('<w:bookmarkStart')
    text = body.index('Hello world')
    end = body.index('<w:bookmarkEnd')
    assert start < text < end


def test_read_refuses_smart_tag(tmp_path):
    path = tmp_path / 'smart-tag.docx'
    doc = Document()
    paragraph = doc.add_paragraph('before ')
    add_smart_tag(paragraph)
    paragraph.add_run(' after')
    doc.save(str(path))

    _, payload = run_cli('read', path)
    block = block_by_id(payload, 'p:0')
    assert block['editable'] is False
    assert block['reason'] == 'inline-mark'
    assert block['text'] == 'before  after'


@pytest.mark.parametrize(('tag', 'attributes'), [
    ('w:sym', {'w:font': 'Wingdings', 'w:char': 'F0E0'}),
    ('w:noBreakHyphen', {}),
    ('w:softHyphen', {}),
    ('w:cr', {}),
    ('w:annotationRef', {}),
])
def test_read_refuses_inline_marks_in_runs(tmp_path, tag, attributes):
    path = tmp_path / 'inline-mark.docx'
    doc = Document()
    paragraph = doc.add_paragraph('alpha ')
    add_run_child(paragraph, tag, attributes)
    paragraph.add_run(' omega')
    doc.save(str(path))

    _, payload = run_cli('read', path)
    block = block_by_id(payload, 'p:0')
    assert block['editable'] is False
    assert block['reason'] == 'inline-mark'


def test_read_renders_no_break_hyphen_in_the_displayed_text(tmp_path):
    path = tmp_path / 'hyphen.docx'
    doc = Document()
    paragraph = doc.add_paragraph('co')
    add_run_child(paragraph, 'w:noBreakHyphen')
    paragraph.add_run('operative research')
    doc.save(str(path))

    _, payload = run_cli('read', path)
    block = block_by_id(payload, 'p:0')
    assert block['text'] == 'co\u2011operative research'
    assert block['reason'] == 'inline-mark'


def test_read_refuses_a_lone_field_character(tmp_path):
    path = tmp_path / 'field-char.docx'
    doc = Document()
    paragraph = doc.add_paragraph('Total: 42')
    add_run_child(paragraph, 'w:fldChar', {'w:fldCharType': 'begin'})
    doc.save(str(path))

    _, payload = run_cli('read', path)
    assert block_by_id(payload, 'p:0')['reason'] == 'field'


def test_read_allows_the_last_rendered_page_break_hint(tmp_path):
    path = tmp_path / 'page-break-hint.docx'
    doc = Document()
    paragraph = doc.add_paragraph()
    add_run_last_rendered_page_break(paragraph, 'paginated')
    doc.save(str(path))

    _, payload = run_cli('read', path)
    assert block_by_id(payload, 'p:0')['editable'] is True

    code, result = save_edits(path, [{'id': 'p:0', 'text': 'paginated text'}])
    assert code == 0 and result['ok'] is True


def test_save_rejects_line_breaks_and_tabs(tmp_path):
    path = tmp_path / 'control.docx'
    doc = Document()
    doc.add_paragraph('line one line two')
    doc.save(str(path))
    before = path.read_bytes()

    for text in ('line one\nline two', 'line one\tline two', 'line one\rline two'):
        code, result = save_edits(path, [{'id': 'p:0', 'text': text}])
        assert code == 4
        assert result['ok'] is False
        assert result['error']['code'] == 'control-character'
        assert path.read_bytes() == before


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
    code, result = save_edits(sample_doc, [{'id': 'p:3', 'text': 'try to edit'}])
    assert code == 4
    assert result['ok'] is False
    assert result['error']['code'] == 'refused'
    assert 'empty-paragraph' in result['error']['message']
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


def test_write_atomic_names_the_temporary_file_stage(tmp_path, monkeypatch):
    def denied(*args, **kwargs):
        raise PermissionError('denied')

    monkeypatch.setattr(docx_blocks.tempfile, 'mkstemp', denied)
    with pytest.raises(docx_blocks.WriteFailure) as info:
        docx_blocks._write_atomic(Document(), tmp_path / 'doc.docx')
    assert info.value.code == 'write-denied'


def test_write_atomic_reports_a_locked_target_and_cleans_up(tmp_path, monkeypatch):
    path = tmp_path / 'doc.docx'
    Document().save(str(path))

    def denied(source, target):
        raise PermissionError('locked')

    monkeypatch.setattr(docx_blocks.os, 'replace', denied)
    with pytest.raises(docx_blocks.WriteFailure) as info:
        docx_blocks._write_atomic(Document(), str(path))
    assert info.value.code == 'file-locked'
    assert list(tmp_path.glob('.dsh-docx-*')) == []


# ------------------------------------------------------------------- argument

def test_save_can_clear_a_paragraph(sample_doc):
    code, result = save_edits(sample_doc, [{'id': 'p:1', 'text': ''}])
    assert code == 0 and result['ok'] is True
    assert result['changed'][0] == {
        'id': 'p:1',
        'before': 'Revenue reached 42 million.',
        'after': '',
    }

    doc = Document(str(sample_doc))
    assert len(doc.paragraphs) == 6
    assert doc.paragraphs[1].text == ''
    assert doc.paragraphs[1].style.name == 'Normal'

    _, payload = run_cli('read', sample_doc)
    block = block_by_id(payload, 'p:1')
    assert block['text'] == ''
    assert block['reason'] == 'empty-paragraph'


def test_save_can_clear_a_table_cell(sample_doc):
    code, result = save_edits(sample_doc, [{'id': 't:0:1:1:0', 'text': ''}])
    assert code == 0 and result['ok'] is True

    doc = Document(str(sample_doc))
    assert doc.tables[0].rows[1].cells[1].text == ''


# -------------------------------------------------------------------- save as

def test_save_as_writes_the_edited_copy_and_keeps_the_source(sample_doc, tmp_path):
    target = tmp_path / 'edited-copy.docx'
    code, result = run_cli('save-as', sample_doc, json.dumps({
        'target': str(target),
        'edits': [{'id': 'p:1', 'text': 'Revenue reached 43 million.'}],
    }))
    assert code == 0 and result['ok'] is True
    assert result['applied'] == ['p:1']
    assert result['target'] == str(target)

    source = Document(str(sample_doc))
    assert source.paragraphs[1].text == 'Revenue reached 42 million.'
    assert target.exists()
    assert Document(str(target)).paragraphs[1].text == 'Revenue reached 43 million.'


def test_save_as_copies_without_edits(sample_doc, tmp_path):
    target = tmp_path / 'plain-copy.docx'
    code, result = run_cli('save-as', sample_doc, json.dumps({'target': str(target), 'edits': []}))
    assert code == 0 and result['applied'] == []
    assert target.exists()
    assert Document(str(target)).paragraphs[1].text == 'Revenue reached 42 million.'


def test_save_as_refuses_an_existing_target(sample_doc, tmp_path):
    target = tmp_path / 'exists.docx'
    target.write_bytes(b'existing')
    code, result = run_cli('save-as', sample_doc, json.dumps({'target': str(target), 'edits': []}))
    assert code == 6
    assert result['error']['code'] == 'target-exists'
    assert target.read_bytes() == b'existing'


def test_save_as_overwrites_only_when_explicitly_allowed(sample_doc, tmp_path):
    target = tmp_path / 'overwrite.docx'
    target.write_bytes(b'existing')
    code, result = run_cli('save-as', sample_doc, json.dumps({
        'target': str(target),
        'edits': [],
        'overwrite': True,
    }))
    assert code == 0 and result['ok'] is True
    assert Document(str(target)).paragraphs[1].text == 'Revenue reached 42 million.'


def test_save_as_refuses_the_source_path(sample_doc):
    code, result = run_cli('save-as', sample_doc, json.dumps({'target': str(sample_doc), 'edits': []}))
    assert code == 2
    assert result['error']['code'] == 'same-path'


def test_save_as_refuses_a_missing_target_directory(sample_doc, tmp_path):
    target = tmp_path / 'no-such-dir' / 'copy.docx'
    code, result = run_cli('save-as', sample_doc, json.dumps({'target': str(target), 'edits': []}))
    assert code == 2
    assert result['error']['code'] == 'target-missing'


def test_save_as_refuses_an_unwritable_edit(sample_doc, tmp_path):
    target = tmp_path / 'copy.docx'
    code, result = run_cli('save-as', sample_doc, json.dumps({
        'target': str(target),
        'edits': [{'id': 'p:3', 'text': 'still empty'}],
    }))
    assert code == 4
    assert result['error']['code'] == 'refused'
    assert not target.exists()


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


# ------------------------------------------------- bilingual formatting (Word)

def test_bilingual_language_markers_keep_a_paragraph_editable(tmp_path):
    """Word writes w:lang/w:noProof per run; that alone is not mixed formatting."""
    path = tmp_path / 'bilingual.docx'
    doc = Document()
    paragraph = doc.add_paragraph()
    chinese = paragraph.add_run('本文使用宋体正文。')
    add_run_language(chinese)
    add_run_no_proof(chinese)
    english = paragraph.add_run(' Times New Roman for English ')
    add_run_language(english, 'en-US')
    doc.save(str(path))

    code, payload = run_cli('read', path)
    assert code == 0
    block = block_by_id(payload, 'p:0')
    assert block['editable'] is True
    assert block['reason'] is None


def test_bilingual_paragraph_keeps_both_runs(tmp_path):
    path = tmp_path / 'bilingual-save.docx'
    doc = Document()
    paragraph = doc.add_paragraph()
    add_run_language(paragraph.add_run('中文正文。'))
    add_run_language(paragraph.add_run(' English term '), 'en-US')
    doc.save(str(path))

    code, payload = run_cli('read', path)
    assert code == 0
    assert block_by_id(payload, 'p:0')['editable'] is True

    text = '中文正文。 English term 已更新。'
    code, result = save_edits(path, [{'id': 'p:0', 'text': text}])
    assert code == 0
    assert result['ok'] is True
    assert result['changed'][0]['after'] == text

    saved = Document(str(path)).paragraphs[0]
    assert saved.text == text
    assert len(saved.runs) == 2


def test_complementary_font_runs_survive_save(tmp_path):
    """宋体 on the Chinese run stays there; Times New Roman stays on the English run."""
    path = tmp_path / 'fonts.docx'
    doc = Document()
    paragraph = doc.add_paragraph()
    chinese = paragraph.add_run('中文正文。')
    add_run_fonts(chinese, eastAsia='宋体')
    english = paragraph.add_run(' Times New Roman ')
    add_run_fonts(english, ascii='Times New Roman', hAnsi='Times New Roman')
    doc.save(str(path))

    code, payload = run_cli('read', path)
    assert code == 0
    assert block_by_id(payload, 'p:0')['editable'] is True

    text = '中文正文。 Times New Roman 已更新。'
    code, result = save_edits(path, [{'id': 'p:0', 'text': text}])
    assert code == 0
    assert result['ok'] is True

    saved = Document(str(path)).paragraphs[0]
    assert saved.text == text
    namespace = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
    fonts = [run._r.rPr.rFonts for run in saved.runs if run._r.rPr is not None and run._r.rPr.rFonts is not None]
    west = [item for item in fonts if item.get(namespace + 'ascii') == 'Times New Roman']
    east = [item for item in fonts if item.get(namespace + 'eastAsia') == '宋体']
    assert west, 'the Latin font must stay on its run'
    assert east, 'the East Asian font must stay on its run'


def test_three_font_paragraph_keeps_every_run(tmp_path):
    """Chinese 宋体 plus English Times New Roman and JhengHei stays three looks."""
    path = tmp_path / 'three-fonts.docx'
    doc = Document()
    paragraph = doc.add_paragraph()
    add_run_fonts(paragraph.add_run('中文宋体正文'), eastAsia='宋体')
    add_run_fonts(paragraph.add_run(' Times New Roman '), ascii='Times New Roman', hAnsi='Times New Roman')
    add_run_fonts(paragraph.add_run('JhengHei'), ascii='Microsoft JhengHei UI', hAnsi='Microsoft JhengHei UI')
    doc.save(str(path))

    code, payload = run_cli('read', path)
    assert code == 0
    assert block_by_id(payload, 'p:0')['editable'] is True

    text = '中文宋体正文 Times New Roman JhengHe'
    code, result = save_edits(path, [{'id': 'p:0', 'text': text}])
    assert code == 0
    assert result['ok'] is True

    saved = Document(str(path)).paragraphs[0]
    assert saved.text == text
    namespace = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
    fonts = [run._r.rPr.rFonts for run in saved.runs if run._r.rPr is not None and run._r.rPr.rFonts is not None]
    assert any(item.get(namespace + 'ascii') == 'Microsoft JhengHei UI' for item in fonts)
    assert any(item.get(namespace + 'ascii') == 'Times New Roman' for item in fonts)
    assert any(item.get(namespace + 'eastAsia') == '宋体' for item in fonts)


def test_tracked_formatting_change_is_refused(tmp_path):
    path = tmp_path / 'rprchange.docx'
    doc = Document()
    paragraph = doc.add_paragraph()
    add_tracked_formatting(paragraph)
    doc.save(str(path))

    code, payload = run_cli('read', path)
    assert code == 0
    block = block_by_id(payload, 'p:0')
    assert block['editable'] is False
    assert block['reason'] == 'tracked-changes'


# ------------------------------------------------------- superscript markers

def _citation_doc(tmp_path):
    path = tmp_path / 'citation.docx'
    doc = Document()
    paragraph = doc.add_paragraph()
    paragraph.add_run('磁流变阻尼器的响应速度较快')
    add_run_superscript(paragraph, '[1]')
    paragraph.add_run('，且可实时调节阻尼力')
    add_run_superscript(paragraph, '[2]')
    paragraph.add_run('。')
    doc.save(str(path))
    return path


def test_superscript_markers_keep_a_paragraph_editable(tmp_path):
    path = _citation_doc(tmp_path)
    code, payload = run_cli('read', path)
    assert code == 0
    block = block_by_id(payload, 'p:0')
    assert block['editable'] is True
    assert block['reason'] is None
    assert block['text'] == '磁流变阻尼器的响应速度较快[1]，且可实时调节阻尼力[2]。'


def test_save_preserves_superscript_markers(tmp_path):
    path = _citation_doc(tmp_path)
    text = '磁流变阻尼器的响应速度很快[1]，且能实时调节阻尼力[2]。'
    code, result = save_edits(path, [{'id': 'p:0', 'text': text}])
    assert code == 0
    assert result['ok'] is True

    saved = Document(str(path)).paragraphs[0]
    assert saved.text == text
    markers = [run for run in saved.runs if docx_blocks.vertical_align(run._r) == 'superscript']
    assert [run.text for run in markers] == ['[1]', '[2]']
    assert '' .join(run.text for run in saved.runs) == text


def test_save_keeps_a_renumbered_superscript_marker(tmp_path):
    path = _citation_doc(tmp_path)
    text = '磁流变阻尼器的响应速度很快[9]，且能实时调节阻尼力[2]。'
    code, result = save_edits(path, [{'id': 'p:0', 'text': text}])
    assert code == 0
    assert result['ok'] is True

    saved = Document(str(path)).paragraphs[0]
    assert saved.text == text
    markers = [run for run in saved.runs if docx_blocks.vertical_align(run._r) == 'superscript']
    assert [run.text for run in markers] == ['[9]', '[2]']


def test_footnote_reference_paragraph_is_locked(tmp_path):
    path = tmp_path / 'footnote.docx'
    doc = Document()
    paragraph = doc.add_paragraph()
    paragraph.add_run('正文带脚注')
    add_footnote_reference(paragraph)
    doc.save(str(path))

    code, payload = run_cli('read', path)
    assert code == 0
    block = block_by_id(payload, 'p:0')
    assert block['editable'] is False
    assert block['reason'] == 'note-reference'
