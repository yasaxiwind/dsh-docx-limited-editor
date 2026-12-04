"""Shared fixtures for the docx_blocks CLI tests."""

import base64
import json
import os
import subprocess
import sys
from pathlib import Path

import pytest
from docx import Document
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Pt

PLUGIN_ROOT = Path(__file__).resolve().parents[1]
SCRIPT = PLUGIN_ROOT / 'lib' / 'docx_blocks.py'

# A 1x1 transparent PNG, enough for python-docx to embed a picture.
PNG_BYTES = base64.b64decode(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='
)


def run_cli(command, path, stdin=None):
    """Run the CLI and return (exit code, parsed stdout JSON)."""
    env = dict(os.environ, PYTHONUTF8='1', PYTHONIOENCODING='utf-8')
    payload = None if stdin is None else stdin.encode('utf-8')
    completed = subprocess.run(
        [sys.executable, str(SCRIPT), command, str(path)],
        input=payload,
        capture_output=True,
        env=env,
        check=False,
    )
    stdout = completed.stdout.decode('utf-8').strip()
    assert stdout, f'no JSON on stdout (stderr: {completed.stderr.decode("utf-8", "replace")})'
    return completed.returncode, json.loads(stdout)


def save_edits(path, edits):
    return run_cli('save', path, json.dumps({'edits': edits}))


def block_by_id(payload, block_id):
    for block in payload['blocks']:
        if block['id'] == block_id:
            return block
    raise AssertionError(f'block {block_id} not in {[b["id"] for b in payload["blocks"]]}')


def paragraph_texts(path):
    doc = Document(str(path))
    return [paragraph.text for paragraph in doc.paragraphs]


def add_hyperlink(paragraph, text='example link'):
    """Append a w:hyperlink carrying one run, as Word writes it."""
    relation_id = paragraph.part.relate_to(
        'https://example.com/',
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',
        is_external=True,
    )
    hyperlink = OxmlElement('w:hyperlink')
    hyperlink.set(qn('r:id'), relation_id)
    run = OxmlElement('w:r')
    node = OxmlElement('w:t')
    node.text = text
    run.append(node)
    hyperlink.append(run)
    paragraph._p.append(hyperlink)


def add_tracked_insert(paragraph, text='inserted'):
    """Append a tracked insertion (w:ins) around one run."""
    insertion = OxmlElement('w:ins')
    insertion.set(qn('w:id'), '1')
    insertion.set(qn('w:author'), 'pytest')
    insertion.set(qn('w:date'), '2020-01-01T00:00:00Z')
    run = OxmlElement('w:r')
    node = OxmlElement('w:t')
    node.text = text
    run.append(node)
    insertion.append(run)
    paragraph._p.append(insertion)


def add_simple_field(paragraph, instruction=' PAGE '):
    """Append a legacy field (w:fldSimple), which the editor never rewrites."""
    field = OxmlElement('w:fldSimple')
    field.set(qn('w:instr'), instruction)
    run = OxmlElement('w:r')
    node = OxmlElement('w:t')
    node.text = '1'
    run.append(node)
    field.append(run)
    paragraph._p.append(field)


def add_content_control(paragraph, text='controlled'):
    """Append a block-level content control inside the paragraph."""
    control = OxmlElement('w:sdt')
    content = OxmlElement('w:sdtContent')
    run = OxmlElement('w:r')
    node = OxmlElement('w:t')
    node.text = text
    run.append(node)
    content.append(run)
    control.append(content)
    paragraph._p.append(control)


def add_run_language(run, value=None, east_asia='zh-CN'):
    """Mark a run's proofing language, as Word does in a Chinese/English paragraph."""
    lang = OxmlElement('w:lang')
    if value is not None:
        lang.set(qn('w:val'), value)
    if east_asia is not None:
        lang.set(qn('w:eastAsia'), east_asia)
    run._r.get_or_add_rPr().append(lang)


def add_run_no_proof(run):
    """Mark a run as excluded from proofing (w:noProof), another non-visual flag."""
    run._r.get_or_add_rPr().append(OxmlElement('w:noProof'))


def add_run_fonts(run, **attributes):
    """Set w:rFonts attributes on one run, e.g. ascii='Times New Roman'."""
    rpr = run._r.get_or_add_rPr()
    fonts = rpr.find(qn('w:rFonts'))
    if fonts is None:
        fonts = OxmlElement('w:rFonts')
        style = rpr.find(qn('w:rStyle'))
        if style is not None:
            style.addnext(fonts)
        else:
            rpr.insert(0, fonts)
    for name, value in attributes.items():
        fonts.set(qn('w:' + name), value)


def add_tracked_formatting(paragraph, text='formatted'):
    """Append a run whose formatting change is tracked (w:rPrChange)."""
    run = paragraph.add_run(text)
    change = OxmlElement('w:rPrChange')
    change.set(qn('w:id'), '7')
    change.set(qn('w:author'), 'pytest')
    change.set(qn('w:date'), '2020-01-01T00:00:00Z')
    change.append(OxmlElement('w:rPr'))
    run._r.get_or_add_rPr().append(change)


def add_run_superscript(paragraph, text):
    """Append a superscript run, the way Word marks a citation like [1]."""
    run = paragraph.add_run(text)
    vert = OxmlElement('w:vertAlign')
    vert.set(qn('w:val'), 'superscript')
    run._r.get_or_add_rPr().append(vert)
    return run


def add_footnote_reference(paragraph):
    """Append a run holding a footnote reference (no editable text)."""
    run = OxmlElement('w:r')
    reference = OxmlElement('w:footnoteReference')
    reference.set(qn('w:id'), '1')
    run.append(reference)
    paragraph._p.append(run)


def add_run_child(paragraph, tag, attributes=None):
    """Append a run whose only children are `w:rPr`-free special elements."""
    run = OxmlElement('w:r')
    child = OxmlElement(tag)
    for name, value in (attributes or {}).items():
        child.set(qn(name), value)
    run.append(child)
    paragraph._p.append(run)
    return run


def add_comment_reference(paragraph, with_style=True):
    """Append a comment anchor run, as Word writes it (rStyle CommentReference)."""
    run = OxmlElement('w:r')
    if with_style:
        rpr = OxmlElement('w:rPr')
        style = OxmlElement('w:rStyle')
        style.set(qn('w:val'), 'CommentReference')
        rpr.append(style)
        run.append(rpr)
    reference = OxmlElement('w:commentReference')
    reference.set(qn('w:id'), '0')
    run.append(reference)
    paragraph._p.append(run)
    return run


def add_bookmark_start(paragraph, bookmark_id='1', name='MyBookmark'):
    node = OxmlElement('w:bookmarkStart')
    node.set(qn('w:id'), bookmark_id)
    node.set(qn('w:name'), name)
    paragraph._p.append(node)
    return node


def add_bookmark_end(paragraph, bookmark_id='1'):
    node = OxmlElement('w:bookmarkEnd')
    node.set(qn('w:id'), bookmark_id)
    paragraph._p.append(node)
    return node


def add_smart_tag(paragraph, text='Shanghai'):
    """Append a legacy smart tag: its runs are not direct children of the paragraph."""
    paragraph._p.append(parse_xml(
        f'<w:smartTag {nsdecls("w")} w:element="place"><w:r><w:t>{text}</w:t></w:r></w:smartTag>'
    ))


def add_run_last_rendered_page_break(paragraph, text='paginated'):
    """Append a run carrying Word's pagination hint next to its text."""
    run = paragraph.add_run(text)
    run._r.append(OxmlElement('w:lastRenderedPageBreak'))
    return run


@pytest.fixture
def sample_doc(tmp_path):
    """A document with a heading, plain text, mixed formatting, an empty paragraph and a table."""
    path = tmp_path / 'sample.docx'
    doc = Document()
    doc.add_heading('Quarterly report', level=1)
    doc.add_paragraph('Revenue reached 42 million.')
    mixed = doc.add_paragraph()
    bold = mixed.add_run('Bold lead: ')
    bold.bold = True
    mixed.add_run('the rest is normal.')
    doc.add_paragraph('')
    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).text = 'Item'
    table.cell(0, 1).text = 'Amount'
    table.cell(1, 0).text = 'Servers'
    table.cell(1, 1).text = '12000'
    doc.add_heading('Conclusion', level=2)
    doc.add_paragraph('Budget execution is 87%.')
    doc.save(str(path))
    return path


@pytest.fixture
def empty_doc(tmp_path):
    path = tmp_path / 'empty.docx'
    Document().save(str(path))
    return path
