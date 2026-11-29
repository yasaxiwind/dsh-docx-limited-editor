"""Shared fixtures for the docx_blocks CLI tests."""

import base64
import json
import os
import subprocess
import sys
from pathlib import Path

import pytest
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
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
