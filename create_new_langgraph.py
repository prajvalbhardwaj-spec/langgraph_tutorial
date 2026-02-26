"""
create_new_langgraph.py
Builds new_langgraph.docx — an enhanced, example-driven LangGraph guide.
Extracts all 44 images from langgraph_documentation.docx and distributes
them across sections with rich formatting: colored callout boxes, dark code
blocks, colored headings, learning objectives, and key takeaways.
"""

import zipfile
import io
from io import BytesIO
from lxml import etree
from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.enum.table import WD_TABLE_ALIGNMENT
import copy
from datetime import date

# ── PATHS ─────────────────────────────────────────────────────────────────────
SOURCE_DOCX = "/Users/mac/Desktop/langgraph_components/langgraph_documentation.docx"
OUTPUT_DOCX = "/Users/mac/Desktop/langgraph_components/new_langgraph.docx"

# ── XML NAMESPACES ─────────────────────────────────────────────────────────────
NS_A  = 'http://schemas.openxmlformats.org/drawingml/2006/main'
NS_R  = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
NS_WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'

# ── COLOR CONSTANTS ────────────────────────────────────────────────────────────
# Heading colors
H1_COLOR = '1A237E'   # deep navy
H2_COLOR = '1B5E20'   # dark green
H3_COLOR = '37474F'   # dark gray

# Callout box colors
TIP_FILL      = 'E8F5E9'; TIP_BORDER      = '2E7D32'
NOTE_FILL     = 'E3F2FD'; NOTE_BORDER     = '1565C0'
WARN_FILL     = 'FFF3E0'; WARN_BORDER     = 'E65100'
OBJ_FILL      = 'E1F5FE'; OBJ_BORDER      = '0277BD'
TAKEAWAY_FILL = 'F1F8E9'; TAKEAWAY_BORDER = '33691E'
OUTPUT_FILL   = 'F5F5F5'; OUTPUT_BORDER   = '90A4AE'
CODE_BG       = '1E1E1E'   # VS Code dark theme


# ══════════════════════════════════════════════════════════════════════════════
# LAYER 1 — IMAGE EXTRACTION
# ══════════════════════════════════════════════════════════════════════════════

class ImageRecord:
    """Holds raw bytes + original dimensions for one extracted image."""
    def __init__(self, seq, data, width_emu, height_emu, filename):
        self.seq        = seq          # 1-based document order
        self.data       = data         # raw PNG bytes
        self.width_emu  = width_emu    # original width in EMU
        self.height_emu = height_emu   # original height in EMU
        self.filename   = filename

    @property
    def width_in(self):
        return self.width_emu / 914400 if self.width_emu else 5.0

    @property
    def height_in(self):
        return self.height_emu / 914400 if self.height_emu else 3.0


def extract_images_in_order(docx_path: str) -> list:
    """
    Extract all embedded images from a .docx in document order.
    Returns a list of ImageRecord objects (1-indexed by seq).
    """
    records = []
    with zipfile.ZipFile(docx_path, 'r') as zf:
        # Build relationship ID → media path map
        rels_root = etree.fromstring(zf.read('word/_rels/document.xml.rels'))
        rel_map = {}
        for r in rels_root:
            if r.get('Type', '').endswith('/image'):
                rel_map[r.get('Id')] = r.get('Target')  # e.g. "media/foo.png"

        # Parse document XML and find blip elements in order
        doc_root = etree.fromstring(zf.read('word/document.xml'))
        blips = list(doc_root.iter('{%s}blip' % NS_A))

        for seq, blip in enumerate(blips, start=1):
            rid = blip.get('{%s}embed' % NS_R)
            target = rel_map.get(rid)
            if not target:
                continue

            # Read image bytes
            img_path = 'word/' + target
            img_data = zf.read(img_path)

            # Walk up to find wp:inline or wp:anchor for dimensions
            cx = cy = None
            parent = blip.getparent()
            while parent is not None:
                tag = parent.tag
                if tag in ('{%s}inline' % NS_WP, '{%s}anchor' % NS_WP):
                    extent = parent.find('{%s}extent' % NS_WP)
                    if extent is not None:
                        cx = int(extent.get('cx', 0))
                        cy = int(extent.get('cy', 0))
                    break
                parent = parent.getparent()

            records.append(ImageRecord(
                seq        = seq,
                data       = img_data,
                width_emu  = cx,
                height_emu = cy,
                filename   = target.split('/')[-1],
            ))

    return records


# ══════════════════════════════════════════════════════════════════════════════
# LAYER 2 — FORMATTING PRIMITIVES
# ══════════════════════════════════════════════════════════════════════════════

def _set_cell_bg_border(cell, fill_hex, border_hex, border_sz='12'):
    """Apply background fill and all-side border to a table cell."""
    tc   = cell._tc
    tcPr = tc.get_or_add_tcPr()

    # Background shading
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'),   'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'),  fill_hex)
    tcPr.append(shd)

    # Borders
    tcBorders = OxmlElement('w:tcBorders')
    for side in ('top', 'left', 'bottom', 'right'):
        b = OxmlElement('w:%s' % side)
        b.set(qn('w:val'),   'single')
        b.set(qn('w:sz'),    border_sz)
        b.set(qn('w:space'), '0')
        b.set(qn('w:color'), border_hex)
        tcBorders.append(b)
    tcPr.append(tcBorders)


def _set_para_shading(p, fill_hex):
    """Apply paragraph-level background shading."""
    pPr = p._p.get_or_add_pPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'),   'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'),  fill_hex)
    pPr.append(shd)


def _set_para_indent(p, left_twips=360):
    pPr = p._p.get_or_add_pPr()
    ind = OxmlElement('w:ind')
    ind.set(qn('w:left'), str(left_twips))
    pPr.append(ind)


def _set_para_spacing(p, before=0, after=60):
    pPr = p._p.get_or_add_pPr()
    spacing = OxmlElement('w:spacing')
    spacing.set(qn('w:before'), str(before))
    spacing.set(qn('w:after'),  str(after))
    pPr.append(spacing)


def add_heading(doc, text, level=1):
    """Add a colored heading. Level 1=navy, 2=green, 3=dark gray."""
    p = doc.add_heading('', level=level)
    run = p.add_run(text)
    run.bold = True
    if level == 1:
        run.font.size  = Pt(16)
        run.font.color.rgb = RGBColor.from_string(H1_COLOR)
    elif level == 2:
        run.font.size  = Pt(13)
        run.font.color.rgb = RGBColor.from_string(H2_COLOR)
    else:
        run.font.size  = Pt(11)
        run.font.italic = True
        run.font.color.rgb = RGBColor.from_string(H3_COLOR)
    return p


def add_para(doc, text, bold=False, italic=False, size=11):
    """Add a normal paragraph."""
    p   = doc.add_paragraph()
    run = p.add_run(text)
    run.bold   = bold
    run.italic = italic
    run.font.size = Pt(size)
    _set_para_spacing(p, before=40, after=60)
    return p


def add_code(doc, text, label=None):
    """
    Add a VS Code-style dark code block (dark gray background, white Courier New).
    Optionally prepend a small language label line.
    """
    if label:
        lp  = doc.add_paragraph()
        lr  = lp.add_run(label)
        lr.font.name   = 'Calibri'
        lr.font.size   = Pt(8)
        lr.font.italic = True
        lr.font.color.rgb = RGBColor(0x78, 0x78, 0x78)
        _set_para_spacing(lp, before=80, after=0)

    # Use a 1×1 table for clean background
    tbl = doc.add_table(rows=1, cols=1)
    tbl.style = 'Table Grid'
    cell = tbl.cell(0, 0)
    _set_cell_bg_border(cell, CODE_BG, '444444', border_sz='4')

    # Cell padding
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for side, val in (('top','80'), ('bottom','80'), ('left','120'), ('right','120')):
        m = OxmlElement('w:%s' % side)
        m.set(qn('w:w'), val)
        m.set(qn('w:type'), 'dxa')
        tcMar.append(m)
    tcPr.append(tcMar)

    p   = cell.paragraphs[0]
    run = p.add_run(text)
    run.font.name  = 'Courier New'
    run.font.size  = Pt(9)
    run.font.color.rgb = RGBColor(0xD4, 0xD4, 0xD4)  # light gray text

    _set_para_spacing(p, before=0, after=0)
    doc.add_paragraph()  # spacing after block
    return tbl


def _add_colored_box(doc, label, text, fill, border, label_color=None, bullets=None):
    """
    Generic colored callout box using a 1-cell table.
    label   : bold header text (e.g. "💡 TIP")
    text    : body text (or None if using bullets)
    bullets : list of strings for bullet points
    """
    tbl  = doc.add_table(rows=1, cols=1)
    tbl.style = 'Table Grid'
    cell = tbl.cell(0, 0)
    _set_cell_bg_border(cell, fill, border, border_sz='12')

    # Cell padding
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for side, val in (('top','100'), ('bottom','100'), ('left','120'), ('right','120')):
        m = OxmlElement('w:%s' % side)
        m.set(qn('w:w'), val)
        m.set(qn('w:type'), 'dxa')
        tcMar.append(m)
    tcPr.append(tcMar)

    # Label paragraph
    lp  = cell.paragraphs[0]
    lr  = lp.add_run(label)
    lr.bold = True
    lr.font.size = Pt(10)
    if label_color:
        lr.font.color.rgb = RGBColor.from_string(label_color)
    _set_para_spacing(lp, before=0, after=40)

    # Body text
    if text:
        bp  = cell.add_paragraph()
        br  = bp.add_run(text)
        br.font.size = Pt(10)
        _set_para_spacing(bp, before=0, after=0)

    # Bullet items
    if bullets:
        for item in bullets:
            bp  = cell.add_paragraph(style='List Bullet')
            br  = bp.add_run(item)
            br.font.size = Pt(10)
            _set_para_spacing(bp, before=0, after=20)

    doc.add_paragraph()  # spacing after box
    return tbl


def add_callout_tip(doc, text):
    return _add_colored_box(doc, 'TIP', text, TIP_FILL, TIP_BORDER, '2E7D32')


def add_callout_note(doc, text):
    return _add_colored_box(doc, 'NOTE', text, NOTE_FILL, NOTE_BORDER, '1565C0')


def add_callout_warning(doc, text):
    return _add_colored_box(doc, 'WARNING', text, WARN_FILL, WARN_BORDER, 'E65100')


def add_learning_objectives(doc, objectives: list):
    """Blue learning-objectives box at section start."""
    return _add_colored_box(
        doc,
        label   = 'Learning Objectives',
        text    = None,
        fill    = OBJ_FILL,
        border  = OBJ_BORDER,
        label_color = '0277BD',
        bullets = objectives,
    )


def add_key_takeaways(doc, takeaways: list):
    """Green key-takeaways box at section end."""
    return _add_colored_box(
        doc,
        label   = 'Key Takeaways',
        text    = None,
        fill    = TAKEAWAY_FILL,
        border  = TAKEAWAY_BORDER,
        label_color = '33691E',
        bullets = takeaways,
    )


def add_expected_output(doc, text, title='Expected Output'):
    """Gray-blue bordered box showing expected program output."""
    tbl  = doc.add_table(rows=1, cols=1)
    tbl.style = 'Table Grid'
    cell = tbl.cell(0, 0)
    _set_cell_bg_border(cell, OUTPUT_FILL, OUTPUT_BORDER, border_sz='6')

    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for side, val in (('top','80'), ('bottom','80'), ('left','120'), ('right','120')):
        m = OxmlElement('w:%s' % side)
        m.set(qn('w:w'), val)
        m.set(qn('w:type'), 'dxa')
        tcMar.append(m)
    tcPr.append(tcMar)

    lp = cell.paragraphs[0]
    lr = lp.add_run(title)
    lr.bold = True
    lr.font.size = Pt(9)
    lr.font.color.rgb = RGBColor(0x45, 0x62, 0x6E)
    _set_para_spacing(lp, before=0, after=30)

    bp  = cell.add_paragraph()
    br  = bp.add_run(text)
    br.font.name  = 'Courier New'
    br.font.size  = Pt(8)
    br.font.color.rgb = RGBColor(0x33, 0x33, 0x33)
    _set_para_spacing(bp, before=0, after=0)

    doc.add_paragraph()
    return tbl


def add_try_it_yourself(doc, code_text):
    """'Try It Yourself' section with a complete runnable script."""
    p   = doc.add_paragraph()
    run = p.add_run('Try It Yourself')
    run.bold = True
    run.font.size = Pt(11)
    run.font.color.rgb = RGBColor.from_string('4A148C')
    _set_para_spacing(p, before=80, after=40)
    add_code(doc, code_text, label='Python')


def add_image(doc, img_record: ImageRecord, caption=None, max_width=5.5):
    """Insert an ImageRecord into the document with optional caption."""
    w = min(img_record.width_in, max_width)
    try:
        doc.add_picture(BytesIO(img_record.data), width=Inches(w))
        last = doc.paragraphs[-1]
        last.alignment = WD_ALIGN_PARAGRAPH.CENTER
    except Exception as e:
        add_para(doc, f'[Image {img_record.seq}: {img_record.filename}]', italic=True)

    if caption:
        cp  = doc.add_paragraph()
        cr  = cp.add_run(caption)
        cr.font.size   = Pt(9)
        cr.font.italic = True
        cr.font.color.rgb = RGBColor(0x60, 0x60, 0x60)
        cp.alignment   = WD_ALIGN_PARAGRAPH.CENTER
        _set_para_spacing(cp, before=20, after=60)

    doc.add_paragraph()


def add_table(doc, headers, rows, col_widths=None):
    """Add a styled bordered table with bold headers."""
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = 'Table Grid'

    # Header row
    hdr_cells = table.rows[0].cells
    for i, h in enumerate(headers):
        hdr_cells[i].text = ''
        p   = hdr_cells[i].paragraphs[0]
        run = p.add_run(h)
        run.bold = True
        run.font.size = Pt(10)
        # Header background
        tc   = hdr_cells[i]._tc
        tcPr = tc.get_or_add_tcPr()
        shd  = OxmlElement('w:shd')
        shd.set(qn('w:val'),   'clear')
        shd.set(qn('w:color'), 'auto')
        shd.set(qn('w:fill'),  'E8EAF6')
        tcPr.append(shd)

    # Data rows
    for row_data in rows:
        row_cells = table.add_row().cells
        for i, cell_text in enumerate(row_data):
            row_cells[i].text = ''
            p   = row_cells[i].paragraphs[0]
            run = p.add_run(cell_text)
            run.font.size = Pt(10)

    doc.add_paragraph()
    return table


def section_break(doc):
    """Add visual spacing between sections."""
    doc.add_paragraph()


def page_break(doc):
    doc.add_page_break()


# ══════════════════════════════════════════════════════════════════════════════
# LAYER 3 — SECTION BUILDERS
# ══════════════════════════════════════════════════════════════════════════════

def build_cover(doc):
    """Cover page with title, subtitle, and date."""
    doc.add_paragraph()
    doc.add_paragraph()

    title = doc.add_paragraph()
    tr    = title.add_run('LangGraph')
    tr.bold = True
    tr.font.size = Pt(36)
    tr.font.color.rgb = RGBColor.from_string(H1_COLOR)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    subtitle = doc.add_paragraph()
    sr = subtitle.add_run('A Practical, Example-Driven Guide to Building\nStateful AI Workflows with LangGraph')
    sr.font.size = Pt(16)
    sr.font.color.rgb = RGBColor.from_string(H2_COLOR)
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph()
    doc.add_paragraph()

    desc = doc.add_paragraph()
    dr = desc.add_run(
        'Covers: Core Concepts · Workflow Patterns · Persistence & Memory\n'
        'Tool-Augmented Agents · Streaming · RAG · Human-in-the-Loop'
    )
    dr.font.size = Pt(12)
    dr.font.color.rgb = RGBColor(0x55, 0x55, 0x55)
    desc.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph()
    date_p = doc.add_paragraph()
    date_r = date_p.add_run(f'February 2026')
    date_r.font.size = Pt(11)
    date_r.font.color.rgb = RGBColor(0x80, 0x80, 0x80)
    date_p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_page_break()


def build_section_1(doc, images):
    """Section 1: What is LangGraph? — img01"""
    add_heading(doc, '1. What is LangGraph?', 1)

    add_learning_objectives(doc, [
        'Understand what LangGraph is and why it was created',
        'Know the difference between LangGraph and LangChain',
        'Understand the graph-based execution model',
        'Know when to choose LangGraph over simpler alternatives',
    ])

    add_para(doc,
        'LangGraph is a Python library built on top of LangChain that lets you design '
        'AI workflows as directed graphs. Instead of writing sequential scripts or complex '
        'if-else chains, you define nodes (processing steps) and edges (connections between '
        'steps), compile them into a graph, and let LangGraph manage execution, state '
        'propagation, parallelism, loops, and persistence automatically.')

    add_para(doc,
        'The core insight of LangGraph is that most real-world AI pipelines are not linear — '
        'they branch, loop, run steps in parallel, and need to remember what happened '
        'earlier. LangGraph provides a clean, declarative model for expressing all of '
        'these patterns without resorting to low-level Python control flow.')

    add_heading(doc, '1.1  Basic Execution Model', 2)
    add_code(doc,
        'Input\n'
        '  ↓\n'
        '[Node A]   ← does some work (LLM call, tool call, transformation)\n'
        '  ↓\n'
        '[Node B]   ← reads Node A\'s output from shared state\n'
        '  ↓\n'
        'Output', label='Concept Diagram')

    add_image(doc, images[0], caption='Figure 1.1 — LangGraph graph execution overview')

    add_heading(doc, '1.2  LangGraph vs LangChain', 2)
    add_para(doc,
        'LangChain provides building blocks (LLM wrappers, prompt templates, output parsers) '
        'and simple linear chain primitives. LangGraph adds the orchestration layer that '
        'handles complex control flow.')

    add_table(doc,
        ['Feature', 'LangChain', 'LangGraph'],
        [
            ['Primary abstraction', 'Chains (linear pipelines)', 'Graphs (nodes + edges)'],
            ['Branching / routing', 'Limited', 'Native conditional edges'],
            ['Parallel execution', 'Manual', 'Built-in fan-out / fan-in'],
            ['Loops / cycles', 'Not supported', 'Native graph cycles'],
            ['State management', 'Passed manually', 'Shared typed state dict'],
            ['Persistence / memory', 'External adapters', 'Built-in checkpointer API'],
            ['Human-in-the-loop', 'Manual workaround', 'Native interrupt() / resume'],
            ['Streaming', 'Callback-based', "stream_mode='messages'"],
        ]
    )

    add_heading(doc, '1.3  Why Graphs?', 2)
    add_para(doc,
        'A graph representation makes control flow explicit and inspectable. '
        'You can visualise exactly which paths exist, add new branches without breaking '
        'existing ones, and parallelise independent steps with a single extra edge — '
        'all things that are awkward with traditional sequential chains.')

    add_callout_note(doc,
        'LangGraph compiles your graph definition (nodes + edges) into a validated, '
        'runnable object. Compilation catches errors like disconnected nodes or missing '
        'edges before you ever run the workflow.')

    add_key_takeaways(doc, [
        'LangGraph models AI pipelines as directed graphs of nodes and edges',
        'Nodes are plain Python functions; edges define execution order',
        'LangGraph handles branching, parallelism, loops, and persistence natively',
        'Use LangGraph when your pipeline has conditional logic, cycles, or shared state',
    ])

    section_break(doc)


def build_section_2(doc, images):
    """Section 2: Core Concepts — imgs 02-09"""
    add_heading(doc, '2. Core Concepts: State, Nodes, Edges, Reducers', 1)

    add_learning_objectives(doc, [
        'Define State as the shared data dictionary that flows through the graph',
        'Write Node functions that read from and write to State',
        'Distinguish normal edges from conditional edges',
        'Use Reducers (Annotated fields) to merge parallel writes safely',
        'Understand the START/END sentinels and graph compilation',
    ])

    # 2.1 State
    add_heading(doc, '2.1  State — The Shared Notepad', 2)
    add_para(doc,
        'State is a typed dictionary shared by all nodes in the graph. Every node '
        'reads what it needs from it, does its work, and returns only the fields it '
        'changed. LangGraph merges those partial updates into the running state '
        'automatically — no node ever sees a stale view.')

    add_image(doc, images[1], caption='Figure 2.1 — State flows through every node')

    add_code(doc,
        'from typing import TypedDict\n\n'
        'class LLMState(TypedDict):\n'
        '    question : str   # INPUT  — what the user asks\n'
        '    answer   : str   # OUTPUT — what the LLM responds with', label='Python')

    add_callout_note(doc,
        'Nodes return only the fields they changed, not the entire state. LangGraph '
        'performs a shallow merge: {**current_state, **node_return_value}.')

    add_image(doc, images[2], caption='Figure 2.2 — State update merge mechanism')

    # 2.2 Nodes
    add_heading(doc, '2.2  Nodes — Functions That Do Work', 2)
    add_para(doc,
        'A node is a regular Python function that accepts the current state as its '
        'only argument and returns a dictionary of the fields it wants to update. '
        'That\'s it — no special base classes, no decorators needed.')

    add_image(doc, images[3], caption='Figure 2.3 — Node function signature')

    add_code(doc,
        'def llm_qa(state: LLMState):\n'
        '    question = state[\'question\']            # read from state\n'
        '    prompt   = f\'Answer: {question}\'\n'
        '    answer   = model.invoke(prompt).content # call the LLM\n'
        '    return {\'answer\': answer}               # write back to state', label='Python')

    add_image(doc, images[4], caption='Figure 2.4 — Node reads state, calls LLM, writes back')

    # 2.3 Edges
    add_heading(doc, '2.3  Edges — Connections Between Nodes', 2)
    add_para(doc,
        'Edges define the order in which nodes run. There are two types: normal '
        'edges (always go from A to B) and conditional edges (call a router '
        'function to decide the next node at runtime).')

    add_image(doc, images[5], caption='Figure 2.5 — Normal vs conditional edges')

    add_table(doc,
        ['Edge type', 'API', 'When to use'],
        [
            ['Normal edge', 'graph.add_edge(A, B)', 'Fixed sequence — always goes from A to B'],
            ['Conditional edge', 'graph.add_conditional_edges(A, router_fn)', 'Dynamic routing — router_fn(state) decides next node'],
        ]
    )

    add_code(doc,
        'from langgraph.graph import StateGraph, START, END\n\n'
        '# Normal edges — fixed path\n'
        'graph.add_edge(START, \'node_a\')\n'
        'graph.add_edge(\'node_a\', END)\n\n'
        '# Conditional edge — router decides path at runtime\n'
        'def router(state):\n'
        '    return \'path_a\' if state[\'score\'] > 5 else \'path_b\'\n\n'
        'graph.add_conditional_edges(\'node_a\', router)', label='Python')

    # 2.4 Reducers
    add_heading(doc, '2.4  Reducers — Merging Parallel Writes', 2)
    add_para(doc,
        'By default, when two nodes write to the same state field, the last writer '
        'wins and earlier values are lost. Reducers change this by specifying a '
        'merge strategy via the Annotated type hint.')

    add_image(doc, images[6], caption='Figure 2.6 — Without reducer vs with operator.add reducer')

    add_code(doc,
        'import operator\n'
        'from typing import Annotated\n\n'
        'class UPSCState(TypedDict):\n'
        '    # Without reducer: last node overwrites → [4]\n'
        '    # With operator.add: all nodes append  → [4, 4, 4]\n'
        '    individual_scores: Annotated[list[int], operator.add]\n\n'
        '# add_messages is another built-in reducer for chat history\n'
        'from langgraph.graph.message import add_messages\n'
        'from langchain_core.messages import BaseMessage\n\n'
        'class ChatState(TypedDict):\n'
        '    messages: Annotated[list[BaseMessage], add_messages]', label='Python')

    add_image(doc, images[7], caption='Figure 2.7 — add_messages reducer appends chat messages')

    add_callout_tip(doc,
        'Use operator.add for accumulating scores or results from parallel nodes. '
        'Use add_messages for chat history — it handles deduplication automatically.')

    add_heading(doc, '2.5  Graph Compilation', 2)
    add_para(doc,
        'After defining all nodes and edges, call graph.compile() to validate the '
        'graph and get a runnable workflow object. Compilation checks for missing '
        'edges, disconnected nodes, and unreachable END states.')

    add_image(doc, images[8], caption='Figure 2.8 — Graph compilation validates the full graph structure')

    add_code(doc,
        'graph = StateGraph(LLMState)\n'
        'graph.add_node(\'llm_qa\', llm_qa)\n'
        'graph.add_edge(START, \'llm_qa\')\n'
        'graph.add_edge(\'llm_qa\', END)\n\n'
        'workflow = graph.compile()   # validates + locks the graph\n\n'
        '# Invoke the compiled workflow\n'
        'result = workflow.invoke({\'question\': \'How far is the Moon?\'})\n'
        'print(result[\'answer\'])', label='Python')

    add_key_takeaways(doc, [
        'State is a TypedDict that flows through every node as a shared dictionary',
        'Nodes are plain Python functions: (state) -> dict',
        'Normal edges always route A→B; conditional edges call a router function',
        'Reducers (Annotated fields) define how parallel writes to the same field are merged',
        'graph.compile() validates the graph and returns a runnable workflow object',
    ])

    section_break(doc)


def build_section_3(doc):
    """Section 3: Installation & Setup — no images"""
    add_heading(doc, '3. Installation & Setup', 1)

    add_learning_objectives(doc, [
        'Install all required LangGraph and LangChain packages',
        'Configure API keys via a .env file',
        'Verify the installation works correctly',
        'Run a minimal end-to-end LangGraph workflow',
    ])

    add_heading(doc, '3.1  Install Packages', 2)
    add_code(doc,
        '# Core LangGraph packages\n'
        'pip install langgraph\n'
        'pip install langchain-openai\n'
        'pip install langchain-community\n'
        'pip install langchain-core\n\n'
        '# Utilities\n'
        'pip install python-dotenv\n'
        'pip install faiss-cpu          # for RAG vector search\n'
        'pip install pypdf              # for PDF loading\n'
        'pip install requests           # for API calls', label='Shell')

    add_callout_tip(doc,
        'Use a virtual environment to keep your project dependencies isolated:\n'
        '  python3 -m venv env\n'
        '  source env/bin/activate  (Mac/Linux)\n'
        '  env\\Scripts\\activate    (Windows)')

    add_heading(doc, '3.2  Configure API Keys', 2)
    add_para(doc,
        'Create a .env file in your project root with your API credentials. '
        'Never commit this file to version control — add it to .gitignore.')

    add_code(doc,
        '# .env file (project root)\n'
        'OPENAI_API_KEY=sk-...\n'
        'ALPHA_VANTAGE_API_KEY=...   # only needed for stock-price tools', label='Shell (.env)')

    add_code(doc,
        '# Load in your Python script\n'
        'from dotenv import load_dotenv\n'
        'load_dotenv()   # reads .env and sets environment variables', label='Python')

    add_heading(doc, '3.3  Verify Installation', 2)
    add_code(doc,
        'python3 -c "from langgraph.graph import StateGraph; print(\'LangGraph OK\')"', label='Shell')

    add_expected_output(doc, 'LangGraph OK')

    add_heading(doc, '3.4  Minimal Working Example', 2)
    add_para(doc,
        'The following script is the simplest possible LangGraph program — '
        'a single node that calls an LLM and returns the answer.')

    add_try_it_yourself(doc,
        'from langgraph.graph import StateGraph, START, END\n'
        'from typing import TypedDict\n'
        'from langchain_openai import ChatOpenAI\n'
        'from dotenv import load_dotenv\n\n'
        'load_dotenv()\n'
        'model = ChatOpenAI(model="gpt-4o-mini")\n\n'
        'class LLMState(TypedDict):\n'
        '    question: str\n'
        '    answer: str\n\n'
        'def llm_qa(state: LLMState):\n'
        '    answer = model.invoke(state[\'question\']).content\n'
        '    return {\'answer\': answer}\n\n'
        'graph = StateGraph(LLMState)\n'
        'graph.add_node(\'llm_qa\', llm_qa)\n'
        'graph.add_edge(START, \'llm_qa\')\n'
        'graph.add_edge(\'llm_qa\', END)\n'
        'workflow = graph.compile()\n\n'
        'result = workflow.invoke({\'question\': \'How far is the Moon?\'})\n'
        'print(result[\'answer\'])')

    add_expected_output(doc,
        'The Moon is approximately 384,400 kilometers (238,855 miles) from Earth on average.\n'
        'This distance varies slightly because the Moon\'s orbit is elliptical.')

    add_key_takeaways(doc, [
        'Install langgraph, langchain-openai, and python-dotenv as minimum requirements',
        'Store API keys in a .env file and load them with load_dotenv()',
        'Always test your installation with a minimal working example before building complex workflows',
    ])

    section_break(doc)


def build_section_4(doc, images):
    """Section 4: Workflow Patterns — imgs 10-24"""
    add_heading(doc, '4. Workflow Patterns', 1)

    add_para(doc,
        'LangGraph supports four fundamental workflow patterns. Each builds on the '
        'same State-Node-Edge foundation but adds a different control-flow mechanism. '
        'Understanding these patterns lets you compose any AI pipeline.')

    add_table(doc,
        ['Pattern', 'Key Feature', 'Use Case'],
        [
            ['Linear', 'Single path A→B→C', 'Simple Q&A, single LLM calls'],
            ['Parallel (Fan-out/in)', 'Multiple nodes run simultaneously', 'Multi-evaluator, independent analyses'],
            ['Conditional (Branching)', 'Router decides next node', 'Sentiment routing, intent classification'],
            ['Iterative (Loop)', 'Graph cycles until exit condition', 'Refinement loops, agentic retry'],
        ]
    )

    section_break(doc)

    # ── 4.1 Simple LLM Workflow ────────────────────────────────────────────────
    add_heading(doc, '4.1  Simple LLM Workflow — Linear Pattern', 2)

    add_learning_objectives(doc, [
        'Build the simplest LangGraph workflow: a single-node Q&A pipeline',
        'Understand the State → Node → Edge → Compile → Invoke lifecycle',
        'Run a minimal working example end-to-end',
    ])

    add_para(doc,
        'The simplest possible LangGraph workflow — a single-step pipeline that takes '
        'a question from the user and returns an answer from the LLM. No branching, '
        'no loops, no parallel steps. This is the "Hello World" of LangGraph.')

    add_heading(doc, 'Flow Diagram', 3)
    add_code(doc,
        'User Question\n'
        '      ↓\n'
        '  [llm_qa]       ← The only node: sends question to LLM, gets answer\n'
        '      ↓\n'
        '    END', label='Diagram')

    add_image(doc, images[9], caption='Figure 4.1 — Simple LLM workflow graph visualization')

    add_heading(doc, 'State', 3)
    add_code(doc,
        'class LLMState(TypedDict):\n'
        '    question : str   # INPUT  — what the user asks\n'
        '    answer   : str   # OUTPUT — what the LLM responds with', label='Python')

    add_heading(doc, 'Node', 3)
    add_code(doc,
        'def llm_qa(state: LLMState):\n'
        '    question = state[\'question\']            # read from state\n'
        '    prompt   = f\'Answer: {question}\'\n'
        '    answer   = model.invoke(prompt).content  # call the LLM\n'
        '    return {\'answer\': answer}                # write back to state', label='Python')

    add_image(doc, images[10], caption='Figure 4.2 — Node receives state, calls LLM, returns update')

    add_heading(doc, 'Graph Setup & Run', 3)
    add_code(doc,
        'graph = StateGraph(LLMState)\n'
        'graph.add_node(\'llm_qa\', llm_qa)\n'
        'graph.add_edge(START, \'llm_qa\')\n'
        'graph.add_edge(\'llm_qa\', END)\n'
        'workflow = graph.compile()\n\n'
        'initial_state = {\'question\': \'How far is the moon from earth?\'}\n'
        'final_state   = workflow.invoke(initial_state)\n'
        'print(final_state[\'answer\'])', label='Python')

    add_image(doc, images[11], caption='Figure 4.3 — Compiled workflow output')

    add_expected_output(doc,
        'The average distance from Earth to the Moon is about 384,400 kilometers\n'
        '(238,855 miles). This distance varies slightly because the Moon orbits Earth\n'
        'in an ellipse rather than a perfect circle.')

    add_try_it_yourself(doc,
        'from langgraph.graph import StateGraph, START, END\n'
        'from typing import TypedDict\n'
        'from langchain_openai import ChatOpenAI\n'
        'from dotenv import load_dotenv\n\n'
        'load_dotenv()\n'
        'model = ChatOpenAI(model="gpt-4o-mini")\n\n'
        'class LLMState(TypedDict):\n'
        '    question: str\n'
        '    answer: str\n\n'
        'def llm_qa(state: LLMState):\n'
        '    answer = model.invoke(state[\'question\']).content\n'
        '    return {\'answer\': answer}\n\n'
        'graph = StateGraph(LLMState)\n'
        'graph.add_node(\'llm_qa\', llm_qa)\n'
        'graph.add_edge(START, \'llm_qa\')\n'
        'graph.add_edge(\'llm_qa\', END)\n'
        'workflow = graph.compile()\n\n'
        'questions = [\n'
        '    "What is the speed of light?",\n'
        '    "Who wrote Romeo and Juliet?",\n'
        '    "What is the capital of France?",\n'
        ']\n'
        'for q in questions:\n'
        '    result = workflow.invoke({"question": q})\n'
        '    print("Q:", q)\n'
        '    print("A:", result["answer"], "\\n")')

    add_callout_tip(doc,
        'Every LangGraph workflow — no matter how complex — is built on these same '
        'three concepts: State, Nodes, and Edges. Conditional branching, parallel '
        'execution, loops, and persistence are all just extensions of this foundation.')

    section_break(doc)

    # ── 4.2 Parallel Workflow ──────────────────────────────────────────────────
    add_heading(doc, '4.2  Parallel Workflow — Fan-out / Fan-in Pattern', 2)

    add_learning_objectives(doc, [
        'Run multiple nodes simultaneously using fan-out from START',
        'Merge parallel results using fan-in to a single final node',
        'Use Annotated + operator.add to safely accumulate parallel writes',
        'Understand why parallel execution is 3× faster than sequential',
    ])

    add_para(doc,
        'This workflow builds an Automated UPSC Essay Evaluation System. It takes a '
        'student\'s essay and evaluates it across 3 dimensions simultaneously '
        '(language, analysis, clarity), then combines all results into one final '
        'report with an average score.')

    add_para(doc,
        'Think of it like a panel of 3 judges each reading and scoring the same essay '
        'simultaneously, then a head judge summarising all their opinions into a final verdict.')

    add_heading(doc, 'Flow Diagram', 3)
    add_code(doc,
        '              Student Essay\n'
        '                    ↓\n'
        '       ┌────────────┼────────────┐\n'
        '       ↓            ↓            ↓\n'
        '  [Language]   [Analysis]   [Clarity]    ← All 3 run SIMULTANEOUSLY\n'
        '       ↓            ↓            ↓\n'
        '       └────────────┼────────────┘\n'
        '                    ↓\n'
        '           [final_evaluation]             ← Waits for all 3 to finish\n'
        '                    ↓\n'
        '                   END', label='Diagram')

    add_image(doc, images[12], caption='Figure 4.4 — Parallel workflow: fan-out from START, fan-in to final_evaluation')

    add_heading(doc, 'State with Reducer', 3)
    add_code(doc,
        'import operator\n'
        'from typing import Annotated\n\n'
        'class UPSCState(TypedDict):\n'
        '    essay             : str\n'
        '    language_feedback : str\n'
        '    analysis_feedback : str\n'
        '    clarity_feedback  : str\n'
        '    overall_feedback  : str\n'
        '    individual_scores : Annotated[list[int], operator.add]  # merged\n'
        '    avg_score         : float', label='Python')

    add_callout_note(doc,
        'individual_scores uses Annotated[list[int], operator.add] so that when all '
        '3 parallel nodes each write [score], LangGraph concatenates them to [s1, s2, s3] '
        'instead of overwriting. Without this reducer, only the last score would survive.')

    add_image(doc, images[13], caption='Figure 4.5 — operator.add reducer concatenates parallel scores')

    add_heading(doc, 'Parallel Nodes', 3)
    add_code(doc,
        'from langchain_core.pydantic_v1 import BaseModel\n\n'
        'class EvaluationSchema(BaseModel):\n'
        '    feedback : str\n'
        '    score    : int   # 0-10\n\n'
        'structured_model = model.with_structured_output(EvaluationSchema)\n\n'
        'def evaluate_language(state: UPSCState):\n'
        '    result = structured_model.invoke(\n'
        '        f"Evaluate grammar and style of: {state[\'essay\']}")\n'
        '    return {\'language_feedback\': result.feedback,\n'
        '            \'individual_scores\': [result.score]}\n\n'
        '# evaluate_analysis and evaluate_thought follow the same pattern', label='Python')

    add_heading(doc, 'Graph Setup (Fan-out + Fan-in)', 3)
    add_code(doc,
        'graph = StateGraph(UPSCState)\n'
        'graph.add_node(\'evaluate_language\', evaluate_language)\n'
        'graph.add_node(\'evaluate_analysis\', evaluate_analysis)\n'
        'graph.add_node(\'evaluate_thought\',  evaluate_thought)\n'
        'graph.add_node(\'final_evaluation\',  final_evaluation)\n\n'
        '# Fan-out: connect START to all 3 parallel nodes\n'
        'graph.add_edge(START, \'evaluate_language\')\n'
        'graph.add_edge(START, \'evaluate_analysis\')\n'
        'graph.add_edge(START, \'evaluate_thought\')\n\n'
        '# Fan-in: all 3 flow into final_evaluation\n'
        'graph.add_edge(\'evaluate_language\', \'final_evaluation\')\n'
        'graph.add_edge(\'evaluate_analysis\', \'final_evaluation\')\n'
        'graph.add_edge(\'evaluate_thought\',  \'final_evaluation\')\n\n'
        'graph.add_edge(\'final_evaluation\', END)\n'
        'workflow = graph.compile()', label='Python')

    add_image(doc, images[14], caption='Figure 4.6 — Fan-out / fan-in graph structure')

    add_expected_output(doc,
        'individual_scores after fan-in: [4, 4, 4]\n\n'
        'overall_feedback: The essay demonstrates basic understanding of the topic\n'
        'but suffers from grammatical errors, lacks analytical depth, and needs\n'
        'clearer structure. Score: 4.0/10\n\n'
        'avg_score: 4.0')

    add_image(doc, images[15], caption='Figure 4.7 — Final evaluation output combining all three scores')

    add_callout_tip(doc,
        'Sequential (3 LLM calls one-by-one): ~9 seconds total.\n'
        'Parallel (3 LLM calls simultaneously): ~3 seconds total.\n'
        'Fan-out is 3× faster for the same result.')

    section_break(doc)

    # ── 4.3 Conditional Workflow ───────────────────────────────────────────────
    add_heading(doc, '4.3  Conditional Workflow — Branching Pattern', 2)

    add_learning_objectives(doc, [
        'Use add_conditional_edges to route between different nodes at runtime',
        'Write a router function that inspects state and returns a node name string',
        'Use structured output (Pydantic schemas) for reliable routing decisions',
        'Build a two-path workflow: positive and negative response branches',
    ])

    add_para(doc,
        'This workflow builds an Automated Customer Review Response System. It reads '
        'a customer review, detects whether it is positive or negative using the LLM, '
        'and automatically sends back a different type of reply for each case.')

    add_heading(doc, 'Flow Diagram', 3)
    add_code(doc,
        '         Customer Review\n'
        '               ↓\n'
        '        [find_sentiment]      ← Is the review positive or negative?\n'
        '               ↓\n'
        '        check_sentiment()     ← Router function (like an if/else)\n'
        '          ↓           ↓\n'
        '      positive      negative\n'
        '          ↓               ↓\n'
        '  [positive_response]  [run_diagnosis]   ← What kind of problem?\n'
        '          ↓               ↓\n'
        '         END      [negative_response]    ← Write empathetic reply\n'
        '                          ↓\n'
        '                         END', label='Diagram')

    add_image(doc, images[16], caption='Figure 4.8 — Conditional workflow with two execution paths')

    add_heading(doc, 'Structured Output for Reliable Routing', 3)
    add_para(doc,
        'Instead of parsing free text from the LLM, we use Pydantic schemas to force '
        'the LLM to return structured data. This makes the routing decision 100% '
        'reliable and predictable.')

    add_code(doc,
        'from pydantic import BaseModel\n'
        'from typing import Literal\n\n'
        'class SentimentSchema(BaseModel):\n'
        '    sentiment: Literal["positive", "negative"]  # MUST return one of these\n\n'
        'class DiagnosisSchema(BaseModel):\n'
        '    issue_type : Literal["UX","Performance","Bug","Support","Other"]\n'
        '    tone       : Literal["angry","frustrated","disappointed","calm"]\n'
        '    urgency    : Literal["low","medium","high"]\n\n'
        'structured_model  = model.with_structured_output(SentimentSchema)\n'
        'structured_model2 = model.with_structured_output(DiagnosisSchema)', label='Python')

    add_heading(doc, 'Router Function', 3)
    add_code(doc,
        'def check_sentiment(state: ReviewState) -> str:\n'
        '    """Returns the name of the next node to execute."""\n'
        '    if state["sentiment"] == "positive":\n'
        '        return "positive_response"\n'
        '    else:\n'
        '        return "run_diagnosis"\n\n'
        '# Wire it up as a conditional edge:\n'
        'graph.add_conditional_edges("find_sentiment", check_sentiment)', label='Python')

    add_image(doc, images[17], caption='Figure 4.9 — Router function decides path based on sentiment')

    add_heading(doc, 'Graph Setup', 3)
    add_code(doc,
        'graph.add_edge(START, "find_sentiment")\n'
        'graph.add_conditional_edges("find_sentiment", check_sentiment)\n'
        'graph.add_edge("positive_response", END)\n'
        'graph.add_edge("run_diagnosis", "negative_response")\n'
        'graph.add_edge("negative_response", END)', label='Python')

    add_image(doc, images[18], caption='Figure 4.10 — Two separate execution paths for positive/negative reviews')

    add_expected_output(doc,
        'Input: "I\'ve been trying to log in for over an hour. The app keeps freezing."\n\n'
        'Step 1 — find_sentiment:  sentiment = "negative"\n'
        'Step 2 — check_sentiment: routes to → run_diagnosis\n'
        'Step 3 — run_diagnosis:   issue_type="Bug", tone="frustrated", urgency="high"\n'
        'Step 4 — negative_response:\n'
        '  "Dear Customer, We sincerely apologize for the inconvenience you\'ve\n'
        '  experienced with our login feature. Our engineering team is investigating\n'
        '  this issue as a high priority..."')

    add_callout_tip(doc,
        'Router functions must return a string matching an existing node name. '
        'LangGraph will raise a validation error at compile time if the router '
        'can return a node name that doesn\'t exist in the graph.')

    section_break(doc)

    # ── 4.4 Iterative Workflow ─────────────────────────────────────────────────
    add_heading(doc, '4.4  Iterative Workflow — Loop Pattern', 2)

    add_learning_objectives(doc, [
        'Create graph cycles using add_edge(node_b, node_a) to loop back',
        'Implement a safety exit condition to prevent infinite loops',
        'Track iteration history using Annotated list reducers',
        'Build a generate → evaluate → optimize refinement loop',
    ])

    add_para(doc,
        'This workflow builds an Automated Tweet Generator and Refinement System. '
        'It writes a tweet on a given topic, a critic evaluates it against quality '
        'criteria, and if it\'s not good enough, an optimizer rewrites it — looping '
        'until the tweet is either approved or the maximum retry limit is hit.')

    add_heading(doc, 'Flow Diagram', 3)
    add_code(doc,
        '         Topic\n'
        '           ↓\n'
        '      [generate]          ← Write a tweet\n'
        '           ↓\n'
        '      [evaluate]          ← Is it good enough?\n'
        '           ↓\n'
        '    route_evaluation()    ← Decision point\n'
        '       ↓         ↓\n'
        '  approved    needs_improvement\n'
        '       ↓         ↓\n'
        '      END    [optimize]   ← Rewrite based on feedback\n'
        '                 ↓\n'
        '            [evaluate]    ← Re-evaluate (LOOP)\n'
        '                 ↓\n'
        '           (repeats until approved OR max iterations)', label='Diagram')

    add_image(doc, images[19], caption='Figure 4.11 — Iterative workflow with generate-evaluate-optimize loop')

    add_heading(doc, 'State with History Tracking', 3)
    add_code(doc,
        'class TweetState(TypedDict):\n'
        '    topic            : str\n'
        '    tweet            : str                                      # latest\n'
        '    evaluation       : Literal["approved","needs_improvement"]\n'
        '    feedback         : str                                      # latest\n'
        '    iteration        : int\n'
        '    max_iteration    : int\n'
        '    tweet_history    : Annotated[list[str], operator.add]      # all versions\n'
        '    feedback_history : Annotated[list[str], operator.add]      # all feedback', label='Python')

    add_heading(doc, 'The Exit Condition (Safety Limit)', 3)
    add_code(doc,
        'def route_evaluation(state: TweetState) -> str:\n'
        '    """Two ways to exit the loop."""\n'
        '    if state["evaluation"] == "approved":\n'
        '        return "approved"          # Quality exit\n'
        '    if state["iteration"] >= state["max_iteration"]:\n'
        '        return "approved"          # Safety exit\n'
        '    return "needs_improvement"     # Keep looping\n\n'
        'graph.add_conditional_edges("evaluate", route_evaluation,\n'
        '    {"approved": END, "needs_improvement": "optimize"})\n'
        'graph.add_edge("optimize", "evaluate")   # ← THIS creates the cycle', label='Python')

    add_image(doc, images[20], caption='Figure 4.12 — Graph cycle: optimize loops back to evaluate')

    add_callout_warning(doc,
        'Always implement a max_iteration safety exit when using graph cycles. '
        'Without it, a strict evaluator could reject every attempt and the graph '
        'would run forever, consuming API credits indefinitely.')

    add_heading(doc, 'History Tracking', 3)
    add_code(doc,
        '# Each time optimize writes a new tweet, it\'s APPENDED (not overwritten):\n'
        'def optimize(state: TweetState):\n'
        '    improved = optimizer_llm.invoke([\n'
        '        SystemMessage("Rewrite to fix: " + state["feedback"]),\n'
        '        HumanMessage(state["tweet"])\n'
        '    ]).content\n'
        '    return {\n'
        '        "tweet"         : improved,\n'
        '        "iteration"     : state["iteration"] + 1,\n'
        '        "tweet_history" : [improved],   # operator.add appends this\n'
        '    }', label='Python')

    add_image(doc, images[21], caption='Figure 4.13 — Tweet history accumulates across iterations')

    add_expected_output(doc,
        'Input: {topic: "srhberhb", iteration: 1, max_iteration: 5}\n\n'
        'Iteration 1:\n'
        '  generate  → "Just discovered that \'srhberhb\' is the new secret code\n'
        '               for understanding adulting..."\n'
        '  evaluate  → evaluation: "approved"\n'
        '  route     → approved → END\n\n'
        'tweet_history: ["Just discovered that \'srhberhb\'..."]\n'
        'feedback_history: ["Original, relatable, lighthearted — solid tweet."]')

    add_image(doc, images[22], caption='Figure 4.14 — Full iterative workflow state after completion')

    section_break(doc)

    # ── 4.5 Pattern Summary ────────────────────────────────────────────────────
    add_heading(doc, '4.5  Pattern Summary', 2)

    add_table(doc,
        ['Workflow', 'Pattern', 'Key LangGraph Feature', 'Use Case'],
        [
            ['Simple LLM',  'Linear',      'StateGraph basics',           'Q&A, single LLM call'],
            ['Parallel',    'Fan-out/in',  'Multiple edges from START + operator.add', 'Multi-eval, parallel analyses'],
            ['Conditional', 'Branching',   'add_conditional_edges',       'Routing, intent detection'],
            ['Iterative',   'Loop/Cycle',  'Graph cycle + exit condition', 'Refinement, agentic retry'],
        ]
    )

    add_image(doc, images[23], caption='Figure 4.15 — All four workflow patterns at a glance')

    add_key_takeaways(doc, [
        'Linear: single path A→B→C — use for simple, sequential pipelines',
        'Parallel: connect START to multiple nodes for simultaneous execution (3× faster)',
        'Conditional: router function returns node name string at runtime',
        'Iterative: add_edge(optimize, evaluate) creates a cycle; always add a safety exit',
        'All patterns share the same State/Node/Edge foundation — mix and combine freely',
    ])

    section_break(doc)


def build_section_5(doc, images):
    """Section 5: Persistence & Memory — imgs 25-29"""
    add_heading(doc, '5. Persistence & Memory', 1)

    add_learning_objectives(doc, [
        'Attach a checkpointer to save state after every node automatically',
        'Use thread_id to run multiple independent conversations simultaneously',
        'Retrieve current and historical state with get_state / get_state_history',
        'Implement time travel: re-run from any past checkpoint',
        'Demonstrate fault tolerance: resume a crashed workflow from last checkpoint',
    ])

    add_para(doc,
        'LangGraph\'s persistence system saves the full workflow state after every '
        'node execution. This enables multi-user conversations, full execution '
        'history, time travel (re-running from any past checkpoint), and fault '
        'tolerance (resuming after a crash).')

    add_para(doc,
        'Think of it like a video game with auto-save checkpoints. Every time you '
        'complete a level (node), the game saves. If you crash or want to replay, '
        'you just load the saved checkpoint.')

    add_heading(doc, '5.1  Adding a Checkpointer', 2)
    add_code(doc,
        'from langgraph.checkpoint.memory import InMemorySaver\n\n'
        'checkpointer = InMemorySaver()\n'
        'workflow = graph.compile(checkpointer=checkpointer)\n\n'
        '# thread_id identifies this conversation session\n'
        'config = {"configurable": {"thread_id": "1"}}\n\n'
        'result = workflow.invoke({"topic": "pizza"}, config=config)', label='Python')

    add_image(doc, images[24], caption='Figure 5.1 — Checkpointer saves state after each node')

    add_callout_note(doc,
        'InMemorySaver stores checkpoints in RAM — data is lost when the process '
        'restarts. For production use, switch to SqliteSaver or PostgresSaver to '
        'persist checkpoints to disk or a database.')

    add_heading(doc, '5.2  Inspecting State', 2)
    add_code(doc,
        '# Get the current (latest) state for a thread\n'
        'current = workflow.get_state(config)\n'
        'print(current.values)   # the full state dict\n'
        'print(current.next)     # which node runs next (empty if done)\n\n'
        '# Get ALL historical snapshots for a thread (newest first)\n'
        'history = list(workflow.get_state_history(config))\n'
        'for snap in history:\n'
        '    print(snap.config["configurable"]["checkpoint_id"])\n'
        '    print(snap.values)', label='Python')

    add_image(doc, images[25], caption='Figure 5.2 — State history showing checkpoints after each node')

    add_heading(doc, '5.3  Multiple Threads', 2)
    add_para(doc,
        'Each unique thread_id maintains a completely isolated state history. '
        'This is how you run multiple independent users or sessions with the same '
        'compiled workflow object.')

    add_code(doc,
        '# Thread 1 — pizza jokes\n'
        'config1 = {"configurable": {"thread_id": "1"}}\n'
        'workflow.invoke({"topic": "pizza"}, config=config1)\n\n'
        '# Thread 2 — pasta jokes (completely independent)\n'
        'config2 = {"configurable": {"thread_id": "2"}}\n'
        'workflow.invoke({"topic": "pasta"}, config=config2)\n\n'
        '# These two threads never interfere — like separate browser tabs', label='Python')

    add_image(doc, images[26], caption='Figure 5.3 — Thread 1 and Thread 2 maintain isolated state histories')

    add_heading(doc, '5.4  Time Travel', 2)
    add_para(doc,
        'Pass a checkpoint_id to re-run the workflow from any past state. This '
        'creates a new branch of history while keeping the original intact.')

    add_code(doc,
        '# Get all history snapshots\n'
        'history = list(workflow.get_state_history(config1))\n\n'
        '# Find the snapshot from step 0 (only topic in state)\n'
        'step0_snap = history[-2]   # second-to-last = step 0\n'
        'past_config = step0_snap.config\n\n'
        '# Re-run from that checkpoint — generates a NEW joke\n'
        'workflow.invoke(None, past_config)   # None = use saved state', label='Python')

    add_expected_output(doc,
        'Original run (thread "1"):\n'
        '  → "Why did the pizza go to the doctor? Because it was feeling saucy!"\n\n'
        'Time travel back to step 0, re-run:\n'
        '  → "Why did the pizza maker go to therapy? Because he kneaded to\n'
        '     work on his dough-crafting skills!"\n\n'
        'Both jokes now exist in thread "1" history — the timeline branched.')

    add_heading(doc, '5.5  Fault Tolerance', 2)
    add_para(doc,
        'If a workflow crashes mid-execution, LangGraph resumes from the last '
        'saved checkpoint. Completed steps are NOT re-executed — only the '
        'remaining steps run.')

    add_code(doc,
        '# step_2 crashes / hangs — step_1 already saved to checkpoint\n'
        'def step_2(state):\n'
        '    import time; time.sleep(1000)   # simulate crash\n\n'
        '# Resume by invoking with the same thread_id (no input needed)\n'
        '# LangGraph detects step_1 is done and resumes at step_2\n'
        'workflow.invoke(None, config={"configurable": {"thread_id": "thread-1"}})', label='Python')

    add_image(doc, images[27], caption='Figure 5.4 — Fault tolerance: resume skips completed steps')

    add_expected_output(doc,
        'Run 1 (crashes):\n'
        '  ✅ step_1 completed → saved: {step1: "done"}\n'
        '  ⏳ step_2 interrupted (crash)\n\n'
        'Run 2 (resumes):\n'
        '  ⏭  step_1 SKIPPED (already done)\n'
        '  ✅ step_2 completes\n'
        '  ✅ step_3 completes\n'
        '  Final State: {input: "start", step1: "done", step2: "done", step3: "done"}')

    add_image(doc, images[28], caption='Figure 5.5 — Complete persistence feature summary')

    add_key_takeaways(doc, [
        'Attach InMemorySaver at compile time: graph.compile(checkpointer=checkpointer)',
        'Use thread_id in config to isolate sessions; same compiled workflow, different data',
        'get_state() fetches latest snapshot; get_state_history() fetches all snapshots',
        'Time travel: pass checkpoint_id + None input to branch from any past checkpoint',
        'Fault tolerance is free: crash recovery resumes automatically from last checkpoint',
    ])

    section_break(doc)


def build_section_6(doc, images):
    """Section 6: Tool-Augmented Agents — imgs 30-32"""
    add_heading(doc, '6. Tool-Augmented Agents', 1)

    add_learning_objectives(doc, [
        'Bind tools to an LLM so it can decide when to use them',
        'Use ToolNode to execute tools automatically when the LLM requests them',
        'Use tools_condition for automatic routing between tools and END',
        'Build a multi-tool agent that can search, calculate, and fetch live data',
    ])

    add_para(doc,
        'A tool-augmented agent connects an LLM to external capabilities: web search, '
        'code execution, API calls, database queries. The LLM decides autonomously '
        'when to call a tool, ToolNode executes it, and the result flows back to '
        'the LLM for synthesis into a final answer.')

    add_heading(doc, '6.1  Architecture', 2)
    add_code(doc,
        'START → chat_node → (tool needed?) → tools → chat_node → END\n'
        '                  ↘ (no tool needed) → END', label='Diagram')

    add_image(doc, images[29], caption='Figure 6.1 — Tool-augmented agent graph: LLM + ToolNode loop')

    add_heading(doc, '6.2  Defining Tools', 2)
    add_code(doc,
        'from langchain_core.tools import tool\n'
        'from langchain_community.tools import DuckDuckGoSearchRun\n'
        'import requests\n\n'
        '# Tool 1: DuckDuckGo web search (no API key needed)\n'
        'search_tool = DuckDuckGoSearchRun(region="us-en")\n\n'
        '# Tool 2: Python code execution\n'
        '@tool\n'
        'def python_repl(code: str) -> dict:\n'
        '    """Execute Python code. Store answer in variable named \'result\'."""\n'
        '    local_vars = {}\n'
        '    try:\n'
        '        exec(code, {}, local_vars)\n'
        '        return {"output": local_vars.get("result", "No result variable found.")}\n'
        '    except Exception as e:\n'
        '        return {"error": str(e)}\n\n'
        '# Tool 3: Live stock price\n'
        '@tool\n'
        'def get_stock_price(symbol: str) -> dict:\n'
        '    """Fetch latest stock price for a symbol (e.g. \'AAPL\')."""\n'
        '    url = f"https://www.alphavantage.co/query?function=GLOBAL_QUOTE&symbol={symbol}&apikey=YOUR_KEY"\n'
        '    return requests.get(url).json()', label='Python')

    add_heading(doc, '6.3  Binding Tools to LLM', 2)
    add_code(doc,
        'llm = ChatOpenAI(model="gpt-4o")\n\n'
        'tools = [get_stock_price, search_tool, python_repl]\n'
        'llm_with_tools = llm.bind_tools(tools)\n\n'
        '# bind_tools() injects tool schemas into every request\n'
        '# The LLM emits tool-call objects; ToolNode actually executes them', label='Python')

    add_image(doc, images[30], caption='Figure 6.2 — Tool binding: LLM emits tool calls, ToolNode executes them')

    add_heading(doc, '6.4  Graph with ToolNode', 2)
    add_code(doc,
        'from langgraph.prebuilt import ToolNode, tools_condition\n\n'
        'def chat_node(state: ChatState):\n'
        '    response = llm_with_tools.invoke(state["messages"])\n'
        '    return {"messages": [response]}\n\n'
        'tool_node = ToolNode(tools)   # executes whatever tool LLM requested\n\n'
        'graph = StateGraph(ChatState)\n'
        'graph.add_node("chat_node", chat_node)\n'
        'graph.add_node("tools", tool_node)\n\n'
        'graph.add_edge(START, "chat_node")\n'
        'graph.add_conditional_edges("chat_node", tools_condition)\n'
        'graph.add_edge("tools", "chat_node")   # loop back for synthesis\n\n'
        'chatbot = graph.compile()', label='Python')

    add_expected_output(doc,
        'User: "Find the stock price of Apple then calculate total cost of 50 shares"\n\n'
        'Flow:\n'
        '  chat_node → calls get_stock_price("AAPL")\n'
        '  tools     → returns {"05. price": "227.76", ...}\n'
        '  chat_node → calls python_repl("result = 227.76 * 50")\n'
        '  tools     → returns {"output": 11388.0}\n'
        '  chat_node → "Apple (AAPL) is trading at $227.76.\n'
        '               The total cost of 50 shares would be $11,388.00."')

    add_image(doc, images[31], caption='Figure 6.3 — Multi-step tool chaining: stock price → Python calculation')

    add_callout_tip(doc,
        'tools_condition is a pre-built router: if the last AIMessage contains '
        'tool_calls, it routes to "tools"; otherwise it routes to END. '
        'This eliminates the need to write a custom router for tool use.')

    add_key_takeaways(doc, [
        'Use @tool decorator to convert any Python function into a LangChain tool',
        'llm.bind_tools(tools) injects tool schemas into every LLM request',
        'ToolNode automatically executes whichever tool the LLM requests',
        'tools_condition routes to tools if LLM emitted tool calls, else END',
        'The tools → chat_node loop allows multi-step tool chaining automatically',
    ])

    section_break(doc)


def build_section_7(doc, images):
    """Section 7: Streaming — imgs 33-36"""
    add_heading(doc, '7. Streaming', 1)

    add_learning_objectives(doc, [
        'Use stream_mode="messages" to receive tokens as they are generated',
        'Distinguish AIMessageChunk (LLM tokens) from ToolMessage (tool results)',
        'Filter out tool_call_chunks to show only readable text output',
        'Build a streaming chatbot that displays responses in real time',
    ])

    add_para(doc,
        'Streaming lets you display LLM responses token-by-token as they are '
        'generated instead of waiting for the complete response. This dramatically '
        'improves perceived responsiveness — users see output immediately rather '
        'than staring at a blank screen for 3-5 seconds.')

    add_heading(doc, '7.1  How Streaming Works', 2)
    add_code(doc,
        'for message_chunk, metadata in chatbot.stream(state, config,\n'
        '                                               stream_mode="messages"):\n'
        '    # message_chunk is either AIMessageChunk or ToolMessage\n'
        '    pass', label='Python')

    add_image(doc, images[32], caption='Figure 7.1 — Streaming: graph emits message chunks as they are produced')

    add_heading(doc, '7.2  Message Chunk Types', 2)
    add_table(doc,
        ['Chunk Type', 'When it appears', 'What it contains'],
        [
            ['AIMessageChunk', 'LLM is generating', 'Text tokens OR tool call JSON fragments'],
            ['ToolMessage', 'After a tool executes', 'The tool\'s full return value'],
        ]
    )

    add_heading(doc, '7.3  Filtering Logic', 2)
    add_code(doc,
        'from langchain_core.messages import AIMessageChunk, ToolMessage\n\n'
        'for message_chunk, metadata in chatbot.stream(state, config,\n'
        '                                               stream_mode="messages"):\n'
        '    if isinstance(message_chunk, AIMessageChunk):\n'
        '        if message_chunk.tool_call_chunks:\n'
        '            continue            # skip raw tool-call JSON fragments\n'
        '        if message_chunk.content:\n'
        '            print(message_chunk.content, end="", flush=True)  # stream tokens\n\n'
        '    elif isinstance(message_chunk, ToolMessage):\n'
        '        print(f"\\n[Tool: {message_chunk.name}]\\n")  # show tool result', label='Python')

    add_image(doc, images[33], caption='Figure 7.2 — Filter logic: skip tool JSON, display text tokens and tool results')

    add_expected_output(doc,
        'User: "What is the stock price of Apple?"\n\n'
        '[Tool: get_stock_price]         ← tool ran, result available\n\n'
        'The current stock price of      ← LLM answer streamed token by token\n'
        'Apple (AAPL) is $227.76.')

    add_heading(doc, '7.4  Complete Streaming Chatbot', 2)
    add_try_it_yourself(doc,
        'from langgraph.graph import StateGraph, START, END\n'
        'from langgraph.prebuilt import ToolNode, tools_condition\n'
        'from langchain_core.messages import BaseMessage, HumanMessage, AIMessageChunk, ToolMessage\n'
        'from langchain_openai import ChatOpenAI\n'
        'from langchain_community.tools import DuckDuckGoSearchRun\n'
        'from langgraph.graph.message import add_messages\n'
        'from typing import TypedDict, Annotated\n'
        'from dotenv import load_dotenv\n\n'
        'load_dotenv()\n\n'
        'llm = ChatOpenAI(model="gpt-4o-mini")\n'
        'search_tool = DuckDuckGoSearchRun()\n'
        'tools = [search_tool]\n'
        'llm_with_tools = llm.bind_tools(tools)\n\n'
        'class ChatState(TypedDict):\n'
        '    messages: Annotated[list[BaseMessage], add_messages]\n\n'
        'def chat_node(state):\n'
        '    return {"messages": [llm_with_tools.invoke(state["messages"])]}\n\n'
        'graph = StateGraph(ChatState)\n'
        'graph.add_node("chat_node", chat_node)\n'
        'graph.add_node("tools", ToolNode(tools))\n'
        'graph.add_edge(START, "chat_node")\n'
        'graph.add_conditional_edges("chat_node", tools_condition)\n'
        'graph.add_edge("tools", "chat_node")\n'
        'chatbot = graph.compile()\n\n'
        'config = {"configurable": {"thread_id": "1"}}\n'
        'user_input = "What is the current weather in New York?"\n'
        'state = {"messages": [HumanMessage(content=user_input)]}\n\n'
        'for chunk, _ in chatbot.stream(state, config, stream_mode="messages"):\n'
        '    if isinstance(chunk, AIMessageChunk):\n'
        '        if not chunk.tool_call_chunks and chunk.content:\n'
        '            print(chunk.content, end="", flush=True)\n'
        '    elif isinstance(chunk, ToolMessage):\n'
        '        print(f"\\n[Tool: {chunk.name}]\\n")\n'
        'print()')

    add_image(doc, images[34], caption='Figure 7.3 — Streaming chatbot output: tool call followed by streamed answer')

    add_image(doc, images[35], caption='Figure 7.4 — Streaming metadata: langgraph_node identifies the producing node')

    add_callout_tip(doc,
        'Use end="" and flush=True in your print() call to display tokens inline '
        'without newlines. The flush=True ensures Python actually writes to stdout '
        'immediately rather than buffering.')

    add_key_takeaways(doc, [
        'stream_mode="messages" yields (chunk, metadata) tuples for every message produced',
        'AIMessageChunk carries either text tokens (content) or tool call fragments',
        'Skip tool_call_chunks — they are raw JSON not useful for display',
        'ToolMessage fires once after a tool completes with the full tool result',
        'Streaming improves perceived speed: users see the first word in milliseconds',
    ])

    section_break(doc)


def build_section_8(doc, images):
    """Section 8: RAG — imgs 37-39"""
    add_heading(doc, '8. RAG — Retrieval-Augmented Generation', 1)

    add_learning_objectives(doc, [
        'Understand the indexing pipeline: PDF → chunks → embeddings → vector store',
        'Build a RAG tool that retrieves relevant chunks at query time',
        'Connect the retriever to a LangGraph agent for document-grounded Q&A',
        'Know when to use RAG vs fine-tuning vs pure LLM knowledge',
    ])

    add_para(doc,
        'RAG (Retrieval-Augmented Generation) fixes a fundamental limitation of LLMs: '
        'they have a knowledge cutoff and no access to your private documents. Instead '
        'of relying on training knowledge, the system retrieves relevant chunks from '
        'your document at query time and feeds them to the LLM as context.')

    add_heading(doc, '8.1  Architecture', 2)
    add_code(doc,
        'PDF File\n'
        '   ↓\n'
        'PyPDFLoader          — loads raw pages\n'
        '   ↓\n'
        'RecursiveCharacterTextSplitter  — splits into 1000-char chunks (200 overlap)\n'
        '   ↓\n'
        'OpenAIEmbeddings     — converts each chunk to a vector\n'
        '   ↓\n'
        'FAISS Vector Store   — stores and indexes all vectors locally\n'
        '   ↓\n'
        'Retriever            — given a query, finds top-4 similar chunks', label='Diagram')

    add_image(doc, images[36], caption='Figure 8.1 — RAG indexing pipeline: PDF to searchable vector store')

    add_heading(doc, '8.2  Building the Index', 2)
    add_code(doc,
        'from langchain_community.document_loaders import PyPDFLoader\n'
        'from langchain_text_splitters import RecursiveCharacterTextSplitter\n'
        'from langchain_openai import OpenAIEmbeddings\n'
        'from langchain_community.vectorstores import FAISS\n\n'
        '# Step 1: Load PDF\n'
        'loader = PyPDFLoader("intro-to-ml.pdf")\n'
        'pages  = loader.load()   # 392 pages\n\n'
        '# Step 2: Split into chunks\n'
        'splitter = RecursiveCharacterTextSplitter(\n'
        '    chunk_size=1000, chunk_overlap=200)\n'
        'chunks = splitter.split_documents(pages)   # → 973 chunks\n\n'
        '# Step 3: Embed and store\n'
        'embeddings   = OpenAIEmbeddings(model="text-embedding-3-small")\n'
        'vector_store = FAISS.from_documents(chunks, embeddings)\n'
        'retriever    = vector_store.as_retriever(\n'
        '    search_type="similarity", search_kwargs={"k": 4})', label='Python')

    add_heading(doc, '8.3  Creating the RAG Tool', 2)
    add_code(doc,
        '@tool\n'
        'def rag_tool(query: str) -> dict:\n'
        '    """Search the PDF for relevant context."""\n'
        '    docs = retriever.invoke(query)\n'
        '    return {\n'
        '        "query"    : query,\n'
        '        "context"  : [d.page_content for d in docs],\n'
        '        "metadata" : [d.metadata for d in docs],\n'
        '    }\n\n'
        '# Bind rag_tool to the LLM\n'
        'llm = ChatOpenAI(model="gpt-4o-mini")\n'
        'llm_with_rag = llm.bind_tools([rag_tool])', label='Python')

    add_image(doc, images[37], caption='Figure 8.2 — RAG tool retrieves top-4 chunks for any query')

    add_heading(doc, '8.4  Graph Structure', 2)
    add_code(doc,
        'graph = StateGraph(ChatState)\n'
        'graph.add_node("chat_node", chat_node)\n'
        'graph.add_node("tools", ToolNode([rag_tool]))\n\n'
        'graph.add_edge(START, "chat_node")\n'
        'graph.add_conditional_edges("chat_node", tools_condition)\n'
        'graph.add_edge("tools", "chat_node")   # loop back with retrieved context\n\n'
        '# Flow for "How do I find the ideal K in KNN?":\n'
        '#   chat_node → calls rag_tool("ideal K value KNN")\n'
        '#   tools     → retrieves 4 relevant PDF chunks\n'
        '#   chat_node → reads chunks, generates grounded answer', label='Python')

    add_expected_output(doc,
        'User: "Using the pdf notes, explain how to find the ideal value of K in KNN"\n\n'
        '[Tool: rag_tool]\n\n'
        'To find the ideal value of K in K-Nearest Neighbors:\n\n'
        '1. Understanding the trade-off: Small K (e.g. K=1) creates complex\n'
        '   boundaries and overfits; large K creates smooth boundaries and underfits.\n\n'
        '2. Cross-validation: Use k-fold cross-validation, testing multiple K values\n'
        '   and selecting the one with lowest validation error.\n\n'
        '3. Odd vs Even: Choose odd K values for binary classification to avoid ties.\n\n'
        '4. Rule of thumb: Start with K = sqrt(n) where n = number of training samples.')

    add_image(doc, images[38], caption='Figure 8.3 — RAG chatbot answer grounded in PDF content with source metadata')

    add_callout_tip(doc,
        'Set chunk_overlap=200 to ensure that sentences split across chunk boundaries '
        'are still captured in at least one chunk. Without overlap, key context at '
        'chunk boundaries is lost.')

    add_key_takeaways(doc, [
        'RAG grounds LLM answers in your documents, eliminating hallucination about private data',
        'Indexing pipeline: PDF → chunks → embeddings → FAISS (runs once at startup)',
        'The RAG tool wraps the retriever so the LLM can decide when to search',
        'Use k=4 chunks to give the LLM enough context without overloading the prompt',
        'FAISS runs locally — no external vector database needed',
    ])

    section_break(doc)


def build_section_9(doc, images):
    """Section 9: Human-in-the-Loop — imgs 40-44"""
    add_heading(doc, '9. Human-in-the-Loop (HITL)', 1)

    add_learning_objectives(doc, [
        'Use interrupt() inside a tool to pause the graph and request human approval',
        'Detect __interrupt__ in the result and surface the question to the user',
        'Resume the graph with Command(resume=decision) to inject the human\'s response',
        'Handle multiple interrupts in a single turn with a while loop',
        'Build a stock chatbot that requires approval before placing orders',
    ])

    add_para(doc,
        'Human-in-the-Loop (HITL) adds a safety layer to autonomous agents: the agent '
        'can reason and call tools freely, but for sensitive actions (placing orders, '
        'executing code), it PAUSES and waits for explicit human approval before '
        'continuing. This is critical for any agent taking real-world actions.')

    add_heading(doc, '9.1  The interrupt() Primitive', 2)
    add_code(doc,
        'from langgraph.types import interrupt\n\n'
        '@tool\n'
        'def purchase_stock(symbol: str, quantity: int) -> dict:\n'
        '    # Graph PAUSES here and waits for human input\n'
        '    decision = interrupt(f"Approve buying {quantity} shares of {symbol}? (yes/no)")\n\n'
        '    if isinstance(decision, str) and decision.lower() == "yes":\n'
        '        return {"status": "success",\n'
        '                "message": f"Purchase order placed for {quantity} shares of {symbol}."}\n'
        '    else:\n'
        '        return {"status": "cancelled",\n'
        '                "message": f"Purchase of {quantity} shares cancelled."}', label='Python')

    add_callout_note(doc,
        'interrupt() does NOT raise an exception. It suspends the entire graph '
        'execution and returns control to the caller. The graph state is saved '
        'automatically. Execution resumes exactly where it stopped when '
        'Command(resume=value) is provided.')

    add_image(doc, images[39], caption='Figure 9.1 — interrupt() pauses graph execution mid-tool')

    add_heading(doc, '9.2  Graph Structure', 2)
    add_code(doc,
        'from langgraph.checkpoint.memory import MemorySaver\n\n'
        '# MemorySaver is REQUIRED for HITL — it saves state at the interrupt point\n'
        'memory = MemorySaver()\n\n'
        'graph = StateGraph(ChatState)\n'
        'graph.add_node("chat_node", chat_node)\n'
        'graph.add_node("tools", ToolNode(tools))\n'
        'graph.add_edge(START, "chat_node")\n'
        'graph.add_conditional_edges("chat_node", tools_condition)\n'
        'graph.add_edge("tools", "chat_node")\n\n'
        'chatbot = graph.compile(checkpointer=memory)   # checkpointer required!', label='Python')

    add_heading(doc, '9.3  Interrupt / Resume Lifecycle', 2)

    add_image(doc, images[40], caption='Figure 9.2 — Full HITL interrupt/resume lifecycle diagram')

    add_code(doc,
        'from langgraph.types import Command\n\n'
        'config = {"configurable": {"thread_id": "1"}}\n\n'
        '# Step 1: Initial invoke (may hit an interrupt)\n'
        'state  = {"messages": [HumanMessage(content=user_input)]}\n'
        'result = chatbot.invoke(state, config=config)\n\n'
        '# Step 2: Check for interrupts\n'
        'interrupts = result.get("__interrupt__", [])\n'
        'if interrupts:\n'
        '    print(f"HITL: {interrupts[0].value}")    # show question to user\n'
        '    decision = input("Your decision: ").strip().lower()\n\n'
        '    # Step 3: Resume with human decision\n'
        '    result = chatbot.invoke(Command(resume=decision), config=config)', label='Python')

    add_image(doc, images[41], caption='Figure 9.3 — Command(resume=decision) injects human response back into tool')

    add_heading(doc, '9.4  Handling Multiple Interrupts', 2)
    add_code(doc,
        '# Some turns may trigger multiple interrupts (multiple sensitive tools)\n'
        '# Use a while loop to handle all of them:\n'
        'result = chatbot.invoke(state, config=config)\n\n'
        'while True:\n'
        '    interrupts = result.get("__interrupt__", [])\n'
        '    if not interrupts:\n'
        '        break\n'
        '    print(f"\\nHITL: {interrupts[0].value}")\n'
        '    decision = input("Your decision: ").strip().lower()\n'
        '    result = chatbot.invoke(Command(resume=decision), config=config)', label='Python')

    add_image(doc, images[42], caption='Figure 9.4 — Multiple interrupts handled sequentially in a while loop')

    add_expected_output(doc,
        'You: purchase 100 shares of Apple if price is under $500\n\n'
        '[Calling Tool: get_stock_price] args: {\'symbol\': \'AAPL\'}\n'
        '[Tool Result: get_stock_price] {"05. price": "274.23", ...}\n\n'
        '[Calling Tool: purchase_stock] args: {\'symbol\': \'AAPL\', \'quantity\': 100}\n\n'
        'HITL: Approve buying 100 shares of AAPL? (yes/no)\n'
        'Your decision: yes\n\n'
        '[Tool Result: purchase_stock] {"status": "success", "message": "Purchase placed."}\n\n'
        'Bot: The current price of AAPL is $274.23, which is under $500.\n'
        '     I have placed an order for 100 shares of Apple.')

    add_image(doc, images[43], caption='Figure 9.5 — Complete HITL stock chatbot interaction with approval flow')

    add_callout_warning(doc,
        'A checkpointer is MANDATORY for HITL. Without one, interrupt() cannot save '
        'the graph state, and Command(resume=...) has nothing to restore. '
        'Always compile with checkpointer=MemorySaver() or equivalent.')

    add_key_takeaways(doc, [
        'interrupt(question) pauses the graph and surfaces a question to the human',
        'The graph state is saved automatically at the interrupt point',
        'Command(resume=answer) injects the human response and resumes execution',
        'Use a while loop to handle turns that trigger multiple interrupts',
        'A checkpointer (MemorySaver) is required for interrupt/resume to work',
    ])

    section_break(doc)


def build_section_10(doc):
    """Section 10: Memory Management — no images"""
    add_heading(doc, '10. Memory Management', 1)

    add_learning_objectives(doc, [
        'Understand the difference between in-session and cross-session memory',
        'Use InMemorySaver for single-session state and SqliteSaver for persistent state',
        'Implement conversation summarization to manage long-running threads',
        'Know when to use thread_id vs checkpoint_id for state retrieval',
    ])

    add_para(doc,
        'LangGraph\'s memory system has two layers: short-term (in-session) memory '
        'managed by the graph\'s own state, and long-term (cross-session) memory '
        'provided by checkpointers. Understanding both is essential for building '
        'production-quality chatbots and agents.')

    add_heading(doc, '10.1  Short-term vs Long-term Memory', 2)
    add_table(doc,
        ['Memory Type', 'Scope', 'Implementation', 'Use Case'],
        [
            ['Short-term', 'Single workflow run', 'Graph state (TypedDict)', 'Pass data between nodes'],
            ['In-session', 'Multi-turn conversation', 'add_messages reducer', 'Chat history within a session'],
            ['Cross-session', 'Persists across restarts', 'InMemorySaver / SqliteSaver', 'User preferences, history'],
        ]
    )

    add_heading(doc, '10.2  Persistent Storage with SqliteSaver', 2)
    add_code(doc,
        'from langgraph.checkpoint.sqlite import SqliteSaver\n\n'
        '# Persists to disk — survives process restarts\n'
        'with SqliteSaver.from_conn_string("./checkpoints.db") as checkpointer:\n'
        '    workflow = graph.compile(checkpointer=checkpointer)\n\n'
        '    # Data survives restarts — same thread_id retrieves past conversations\n'
        '    config = {"configurable": {"thread_id": "user_alice_session_1"}}\n'
        '    result = workflow.invoke(state, config=config)', label='Python')

    add_callout_tip(doc,
        'For production deployments, use SqliteSaver (local disk) or PostgresSaver '
        '(cloud database) instead of InMemorySaver. InMemorySaver is only suitable '
        'for development and testing — all data is lost on restart.')

    add_heading(doc, '10.3  Managing Long Conversations', 2)
    add_para(doc,
        'For long-running chatbots, the message history can grow very large, '
        'eventually exceeding the LLM\'s context window. The solution is to '
        'periodically summarise the conversation and trim old messages.')

    add_code(doc,
        'def summarize_if_needed(state: ChatState):\n'
        '    """Summarize history if messages exceed threshold."""\n'
        '    if len(state["messages"]) < 20:\n'
        '        return {}   # no change needed\n\n'
        '    # Summarize old messages\n'
        '    summary = model.invoke([\n'
        '        SystemMessage("Summarize this conversation in 3 sentences:"),\n'
        '        *state["messages"][:-4],   # all but last 4\n'
        '    ]).content\n\n'
        '    # Keep summary + last 4 messages\n'
        '    return {"messages": [\n'
        '        SystemMessage(f"Conversation summary: {summary}"),\n'
        '        *state["messages"][-4:],\n'
        '    ]}', label='Python')

    add_key_takeaways(doc, [
        'Graph state (TypedDict) handles short-term, within-run data passing',
        'add_messages reducer enables multi-turn conversation history within a session',
        'InMemorySaver: development only — data lost on restart',
        'SqliteSaver / PostgresSaver: production — persists across restarts',
        'For long conversations, implement summarization to stay within context window limits',
    ])

    section_break(doc)


def build_appendix(doc):
    """Appendix: Pattern Comparison Table + Glossary"""
    add_heading(doc, 'Appendix A: Pattern Comparison Table', 1)

    add_table(doc,
        ['Pattern', 'Nodes', 'Edges', 'State Features', 'Best For'],
        [
            ['Linear', '1-3', 'add_edge only', 'Simple TypedDict', 'Q&A, transformations'],
            ['Parallel', '3+ parallel + 1 final', 'Multiple from START', 'Annotated + operator.add', 'Multi-eval, speed optimization'],
            ['Conditional', '2+ branches', 'add_conditional_edges', 'Literal type fields', 'Routing, classification'],
            ['Iterative', 'Cycle of 2-3', 'Cycle edge + conditional exit', 'History lists, counter', 'Refinement, agents'],
            ['Persistence', 'Any', 'Any', 'All of above', 'Multi-user, crash recovery'],
            ['HITL', 'chat + tools', 'tools_condition', 'add_messages', 'Sensitive actions'],
        ]
    )

    section_break(doc)

    add_heading(doc, 'Appendix B: Glossary', 1)

    terms = [
        ('State', 'A TypedDict shared by all nodes. Nodes read from it and return partial updates.'),
        ('Node', 'A Python function (state) -> dict that reads state and returns updates.'),
        ('Edge', 'A connection between two nodes. Normal edges are fixed; conditional edges call a router.'),
        ('Reducer', 'A merge function for state fields written by multiple nodes simultaneously. Defined via Annotated[type, fn].'),
        ('Checkpointer', 'A storage backend (InMemorySaver, SqliteSaver) that saves state after each node.'),
        ('thread_id', 'A unique identifier for an independent conversation or session.'),
        ('checkpoint_id', 'A unique identifier for a specific saved state snapshot.'),
        ('interrupt()', 'Pauses graph execution and surfaces a question to the human. Requires a checkpointer.'),
        ('Command(resume=x)', 'Resumes a paused graph, injecting x as the return value of interrupt().'),
        ('ToolNode', 'Pre-built LangGraph node that executes tool calls found in the last AI message.'),
        ('tools_condition', 'Pre-built router: routes to "tools" if LLM emitted tool calls, else END.'),
        ('add_messages', 'Built-in reducer for chat message lists. Appends new messages without overwriting.'),
        ('Fan-out', 'Connecting START to multiple nodes triggers parallel execution of all of them.'),
        ('Fan-in', 'Multiple nodes connecting to one node — LangGraph waits for all to finish first.'),
        ('RAG', 'Retrieval-Augmented Generation: fetch relevant document chunks at query time to ground LLM answers.'),
        ('FAISS', 'Facebook AI Similarity Search — a fast, local vector similarity index. No external DB needed.'),
        ('stream_mode', "Pass stream_mode='messages' to .stream() to receive tokens as they are generated."),
        ('Time Travel', 'Re-running a workflow from any past checkpoint_id, creating a new branch of history.'),
    ]

    for term, definition in terms:
        p = doc.add_paragraph()
        run_term = p.add_run(term + ':  ')
        run_term.bold = True
        run_term.font.size = Pt(10)
        run_term.font.color.rgb = RGBColor.from_string(H2_COLOR)
        run_def = p.add_run(definition)
        run_def.font.size = Pt(10)
        _set_para_spacing(p, before=40, after=20)


# ══════════════════════════════════════════════════════════════════════════════
# ENTRY POINT
# ══════════════════════════════════════════════════════════════════════════════

def main():
    print('Step 1: Extracting images from langgraph_documentation.docx ...')
    images = extract_images_in_order(SOURCE_DOCX)
    print(f'        Extracted {len(images)} images.')

    # Index images 0-based for easy access (images[0] = seq 1, etc.)
    # Already 0-indexed: images[0] through images[43]

    print('Step 2: Building new_langgraph.docx ...')
    doc = Document()

    # Page margins
    for section in doc.sections:
        section.top_margin    = Cm(2.5)
        section.bottom_margin = Cm(2.5)
        section.left_margin   = Cm(2.5)
        section.right_margin  = Cm(2.5)

    # ── Build all sections ──────────────────────────────────────────────────
    build_cover(doc)

    # Section 1: What is LangGraph? — img01 (index 0)
    build_section_1(doc, images)
    page_break(doc)

    # Section 2: Core Concepts — imgs 02-09 (indices 1-8)
    build_section_2(doc, images)
    page_break(doc)

    # Section 3: Installation — no images
    build_section_3(doc)
    page_break(doc)

    # Section 4: Workflow Patterns — imgs 10-24 (indices 9-23)
    build_section_4(doc, images)
    page_break(doc)

    # Section 5: Persistence — imgs 25-29 (indices 24-28)
    build_section_5(doc, images)
    page_break(doc)

    # Section 6: Tool-Augmented Agents — imgs 30-32 (indices 29-31)
    build_section_6(doc, images)
    page_break(doc)

    # Section 7: Streaming — imgs 33-36 (indices 32-35)
    build_section_7(doc, images)
    page_break(doc)

    # Section 8: RAG — imgs 37-39 (indices 36-38)
    build_section_8(doc, images)
    page_break(doc)

    # Section 9: HITL — imgs 40-44 (indices 39-43)
    build_section_9(doc, images)
    page_break(doc)

    # Section 10: Memory Management — no images
    build_section_10(doc)
    page_break(doc)

    # Appendix
    build_appendix(doc)

    # ── Save ────────────────────────────────────────────────────────────────
    print(f'Step 3: Saving to {OUTPUT_DOCX} ...')
    doc.save(OUTPUT_DOCX)
    print('Done!')

    # ── Verification ────────────────────────────────────────────────────────
    print('\nVerification:')
    verify_doc = Document(OUTPUT_DOCX)
    inline_count = len(verify_doc.inline_shapes)
    print(f'  Inline shapes (images): {inline_count}  (expected 44)')
    headings = [p.text for p in verify_doc.paragraphs
                if p.style.name.startswith('Heading')]
    print(f'  Heading paragraphs    : {len(headings)}')
    print(f'  Total paragraphs      : {len(verify_doc.paragraphs)}')
    print(f'  Total tables          : {len(verify_doc.tables)}')
    print(f'\nOutput saved to: {OUTPUT_DOCX}')


if __name__ == '__main__':
    main()
