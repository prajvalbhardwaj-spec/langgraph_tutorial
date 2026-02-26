"""
enhance_doc.py
Rewrites langgraph_documentation.docx with rich content drawn from the
5 source .txt files in the same directory.
"""

from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import copy

DOC_PATH = "/Users/mac/Desktop/langgraph_components/langgraph_documentation.docx"

# ── helpers ──────────────────────────────────────────────────────────────────

def add_heading(doc, text, level=1):
    p = doc.add_heading(text, level=level)
    return p


def add_para(doc, text, bold=False, italic=False):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.bold = bold
    run.italic = italic
    return p


def add_code(doc, text):
    """Add a preformatted code block paragraph with gray shading."""
    p = doc.add_paragraph()
    p.style = doc.styles['Normal']
    # Paragraph shading (light gray)
    pPr = p._p.get_or_add_pPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), 'F2F2F2')
    pPr.append(shd)
    # Indent
    ind = OxmlElement('w:ind')
    ind.set(qn('w:left'), '360')
    pPr.append(ind)
    run = p.add_run(text)
    run.font.name = 'Courier New'
    run.font.size = Pt(9)
    return p


def add_callout(doc, label, text):
    """Bold label + normal text in an indented paragraph."""
    p = doc.add_paragraph()
    pPr = p._p.get_or_add_pPr()
    ind = OxmlElement('w:ind')
    ind.set(qn('w:left'), '360')
    pPr.append(ind)
    run_label = p.add_run(label + "  ")
    run_label.bold = True
    run_text = p.add_run(text)
    return p


def add_table(doc, headers, rows):
    """Add a simple bordered table."""
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = 'Table Grid'
    # Header row
    hdr_cells = table.rows[0].cells
    for i, h in enumerate(headers):
        hdr_cells[i].text = h
        for run in hdr_cells[i].paragraphs[0].runs:
            run.bold = True
    # Data rows
    for row_data in rows:
        row_cells = table.add_row().cells
        for i, cell_text in enumerate(row_data):
            row_cells[i].text = cell_text
    return table


def section_break(doc):
    doc.add_paragraph()


# ── BUILD DOCUMENT ────────────────────────────────────────────────────────────

def build_document():
    doc = Document()

    # Page margins
    for section in doc.sections:
        section.top_margin = Cm(2.5)
        section.bottom_margin = Cm(2.5)
        section.left_margin = Cm(2.5)
        section.right_margin = Cm(2.5)

    # ── TITLE PAGE ────────────────────────────────────────────────────────────
    title = doc.add_heading("LangGraph: Comprehensive Reference Guide", 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub = doc.add_paragraph("A practical, example-driven guide to building stateful AI workflows")
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_page_break()

    # ── SECTION 1 — What is LangGraph ────────────────────────────────────────
    add_heading(doc, "1. What is LangGraph?", 1)

    add_para(doc,
        "LangGraph is a Python library built on top of LangChain that lets you design "
        "AI workflows as directed graphs. Instead of writing sequential scripts or complex "
        "if-else chains, you define nodes (processing steps) and edges (connections between "
        "steps), compile them into a graph, and let LangGraph manage execution, state "
        "propagation, parallelism, loops, and persistence automatically.")

    add_para(doc,
        "The core insight of LangGraph is that most real-world AI pipelines are not linear — "
        "they branch, loop, run steps in parallel, and need to remember what happened "
        "earlier. LangGraph provides a clean model for expressing all of these patterns.")

    add_heading(doc, "1.1  Basic Flow", 2)
    add_code(doc,
        "Input\n"
        "  ↓\n"
        "[Node A]   ← does some work (LLM call, tool call, transformation)\n"
        "  ↓\n"
        "[Node B]   ← reads output of A from shared state\n"
        "  ↓\n"
        "Output")

    add_heading(doc, "1.2  LangGraph vs LangChain", 2)
    add_table(doc,
        ["Feature", "LangChain", "LangGraph"],
        [
            ["Primary abstraction", "Chains (linear pipelines)", "Graphs (nodes + edges)"],
            ["Branching / routing", "Limited", "Native conditional edges"],
            ["Parallel execution", "Manual", "Built-in fan-out/fan-in"],
            ["Loops / cycles", "Not supported", "Native graph cycles"],
            ["State management", "Passed manually", "Shared typed state dict"],
            ["Persistence / memory", "External adapters", "Built-in checkpointer API"],
            ["Human-in-the-loop", "Manual", "Native interrupt() / resume"],
            ["Streaming", "Callback-based", "stream_mode='messages'"],
        ]
    )

    add_heading(doc, "1.3  Why Graphs?", 2)
    add_para(doc,
        "A graph representation makes control flow explicit and inspectable. "
        "You can visualise exactly which paths exist, add new branches without "
        "breaking existing ones, and parallelise independent steps with a single "
        "extra edge — all things that are awkward with traditional chains.")

    section_break(doc)

    # ── SECTION 2 — Core Concepts ─────────────────────────────────────────────
    add_heading(doc, "2. Core Concepts: State, Nodes, Edges, Reducers", 1)

    # 2.1 State
    add_heading(doc, "2.1  State", 2)
    add_para(doc,
        "State is a typed dictionary shared by all nodes in the graph. Each node "
        "reads from it and writes back a partial update. LangGraph merges those "
        "partial updates into the running state automatically.")
    add_code(doc,
        "from typing import TypedDict\n\n"
        "class LLMState(TypedDict):\n"
        "    question : str   # INPUT  — what the user asks\n"
        "    answer   : str   # OUTPUT — what the LLM responds with")
    add_callout(doc, "Key point:",
        "Nodes never replace the whole state. They return only the fields they "
        "changed, and LangGraph merges those into the existing state dict.")

    # 2.2 Nodes
    add_heading(doc, "2.2  Nodes", 2)
    add_para(doc,
        "A node is a regular Python function that accepts the current state and "
        "returns a dict with the fields it wants to update.")
    add_code(doc,
        "def llm_qa(state: LLMState):\n"
        "    question = state['question']            # read from state\n"
        "    prompt   = f'Answer: {question}'\n"
        "    answer   = model.invoke(prompt).content # call the LLM\n"
        "    return {'answer': answer}               # write back to state")

    # 2.3 Edges
    add_heading(doc, "2.3  Edges", 2)
    add_para(doc,
        "Edges define the order in which nodes run. There are two kinds:")
    add_table(doc,
        ["Edge type", "API", "Behaviour"],
        [
            ["Normal edge", "graph.add_edge(A, B)", "Always goes from A to B"],
            ["Conditional edge", "graph.add_conditional_edges(A, router_fn)", "Calls router_fn(state) and routes to whichever node it returns"],
        ]
    )
    add_code(doc,
        "from langgraph.graph import StateGraph, START, END\n\n"
        "graph = StateGraph(LLMState)\n"
        "graph.add_node('llm_qa', llm_qa)\n"
        "graph.add_edge(START, 'llm_qa')   # start here\n"
        "graph.add_edge('llm_qa', END)     # finish here\n"
        "workflow = graph.compile()         # validate + lock the graph")

    # 2.4 Reducers
    add_heading(doc, "2.4  Reducers (Annotated Fields)", 2)
    add_para(doc,
        "By default, when two nodes write to the same state field, the last "
        "writer wins and earlier values are lost. Reducers change this behaviour "
        "by specifying a merge strategy.")
    add_code(doc,
        "import operator\n"
        "from typing import Annotated\n\n"
        "class UPSCState(TypedDict):\n"
        "    individual_scores: Annotated[list[int], operator.add]  # lists get concatenated\n\n"
        "# Without reducer: last node overwrites → [4]\n"
        "# With operator.add:  all nodes append → [4, 4, 4]")
    add_callout(doc, "Common reducers:",
        "operator.add (concatenate lists)  •  add_messages (append chat messages)  "
        "•  Custom lambda for domain-specific merging")

    section_break(doc)

    # ── SECTION 3 — Installation & Setup ─────────────────────────────────────
    add_heading(doc, "3. Installation & Setup", 1)

    add_heading(doc, "3.1  Install packages", 2)
    add_code(doc,
        "pip install langgraph langchain-openai langchain-community\n"
        "pip install langchain-core python-dotenv faiss-cpu")

    add_heading(doc, "3.2  Environment variables", 2)
    add_code(doc,
        "# .env file (project root)\n"
        "OPENAI_API_KEY=sk-...\n"
        "ALPHA_VANTAGE_API_KEY=...   # only needed for stock-price tools")

    add_heading(doc, "3.3  Verify installation", 2)
    add_code(doc,
        "python3 -c \"from langgraph.graph import StateGraph; print('LangGraph OK')\"")

    add_heading(doc, "3.4  Minimal working example", 2)
    add_code(doc,
        "from langgraph.graph import StateGraph, START, END\n"
        "from typing import TypedDict\n"
        "from langchain_openai import ChatOpenAI\n"
        "from dotenv import load_dotenv\n\n"
        "load_dotenv()\n"
        "model = ChatOpenAI()\n\n"
        "class LLMState(TypedDict):\n"
        "    question: str\n"
        "    answer: str\n\n"
        "def llm_qa(state: LLMState):\n"
        "    answer = model.invoke(state['question']).content\n"
        "    return {'answer': answer}\n\n"
        "graph = StateGraph(LLMState)\n"
        "graph.add_node('llm_qa', llm_qa)\n"
        "graph.add_edge(START, 'llm_qa')\n"
        "graph.add_edge('llm_qa', END)\n"
        "workflow = graph.compile()\n\n"
        "result = workflow.invoke({'question': 'How far is the Moon?'})\n"
        "print(result['answer'])")

    section_break(doc)

    # ── SECTION 4 — Workflow Patterns ─────────────────────────────────────────
    add_heading(doc, "4. Workflow Patterns", 1)
    add_para(doc,
        "LangGraph supports four fundamental workflow patterns. Each builds on the "
        "same State-Node-Edge foundation but adds a different control-flow mechanism.")

    # 4.1 Simple LLM Workflow
    add_heading(doc, "4.1  Simple LLM Workflow (Linear)", 2)
    add_para(doc,
        "The simplest possible LangGraph workflow: a single node that takes a "
        "question and returns an LLM answer. No branching, no loops, no parallelism. "
        "This is the 'Hello World' of LangGraph.")

    add_heading(doc, "Flow diagram", 3)
    add_code(doc,
        "User Question\n"
        "      ↓\n"
        "  [llm_qa]     ← The only node — sends question to GPT and gets answer\n"
        "      ↓\n"
        "    END")

    add_heading(doc, "State", 3)
    add_code(doc,
        "class LLMState(TypedDict):\n"
        "    question : str   # INPUT  — what the user asks\n"
        "    answer   : str   # OUTPUT — what the LLM responds with")

    add_heading(doc, "Node", 3)
    add_code(doc,
        "def llm_qa(state: LLMState):\n"
        "    question = state['question']           # read from state\n"
        "    prompt   = f'Answer: {question}'\n"
        "    answer   = model.invoke(prompt).content # call the LLM\n"
        "    return {'answer': answer}              # write back to state")

    add_heading(doc, "Graph setup & run", 3)
    add_code(doc,
        "graph = StateGraph(LLMState)\n"
        "graph.add_node('llm_qa', llm_qa)\n"
        "graph.add_edge(START, 'llm_qa')\n"
        "graph.add_edge('llm_qa', END)\n"
        "workflow = graph.compile()\n\n"
        "initial_state = {'question': 'How far is moon from the earth?'}\n"
        "final_state   = workflow.invoke(initial_state)\n"
        "print(final_state['answer'])")

    add_heading(doc, "Example", 3)
    add_code(doc,
        "Input  : { question: 'How far is moon from the earth?' }\n\n"
        "Inside llm_qa:\n"
        "  - reads 'question' from state\n"
        "  - forms prompt: 'Answer the following: How far is moon...'\n"
        "  - calls GPT → gets response\n"
        "  - returns { answer: 'The average distance is about 384,400 km' }\n\n"
        "Final State:\n"
        "  { question: 'How far is moon from the earth?',\n"
        "    answer:   'The average distance from Earth to Moon is ~384,400 km' }")

    add_callout(doc, "Key concept:", "Every LangGraph workflow — however complex — is built on the same three "
        "primitives: State, Nodes, and Edges. This workflow is the skeleton of everything else.")

    section_break(doc)

    # 4.2 Conditional Workflow
    add_heading(doc, "4.2  Conditional Workflow (Branching)", 2)
    add_para(doc,
        "Builds an Automated Customer Review Response System. The workflow reads a "
        "customer review, detects whether it is positive or negative, and automatically "
        "sends back a different type of reply for each case.")

    add_heading(doc, "Flow diagram", 3)
    add_code(doc,
        "         Customer Review\n"
        "               ↓\n"
        "        [find_sentiment]      ← Is the review positive or negative?\n"
        "               ↓\n"
        "        check_sentiment()     ← Decision point (like an if/else)\n"
        "          ↓           ↓\n"
        "      positive      negative\n"
        "          ↓               ↓\n"
        "  [positive_response]  [run_diagnosis]   ← What kind of problem is it?\n"
        "          ↓               ↓\n"
        "         END      [negative_response]    ← Write empathetic reply\n"
        "                          ↓\n"
        "                         END")

    add_heading(doc, "State", 3)
    add_code(doc,
        "from typing import Literal\n\n"
        "class ReviewState(TypedDict):\n"
        "    review    : str                              # the original review text\n"
        "    sentiment : Literal['positive','negative']  # detected sentiment\n"
        "    diagnosis : dict                            # issue details (negative only)\n"
        "    response  : str                             # the final reply message")

    add_heading(doc, "Structured output schemas", 3)
    add_code(doc,
        "from pydantic import BaseModel\n\n"
        "class SentimentSchema(BaseModel):\n"
        "    sentiment: Literal['positive', 'negative']\n\n"
        "class DiagnosisSchema(BaseModel):\n"
        "    issue_type : Literal['UX','Performance','Bug','Support','Other']\n"
        "    tone       : Literal['angry','frustrated','disappointed','calm']\n"
        "    urgency    : Literal['low','medium','high']\n\n"
        "structured_model  = model.with_structured_output(SentimentSchema)\n"
        "structured_model2 = model.with_structured_output(DiagnosisSchema)")

    add_heading(doc, "Router function", 3)
    add_code(doc,
        "def check_sentiment(state: ReviewState) -> str:\n"
        "    if state['sentiment'] == 'positive':\n"
        "        return 'positive_response'\n"
        "    return 'run_diagnosis'\n\n"
        "graph.add_conditional_edges('find_sentiment', check_sentiment)")

    add_heading(doc, "Example", 3)
    add_code(doc,
        "Input: \"I've been trying to log in for over an hour now, and the app keeps\n"
        "        freezing on the authentication screen.\"\n\n"
        "Step 1 — find_sentiment: sentiment = 'negative'\n"
        "Step 2 — check_sentiment routes to run_diagnosis\n"
        "Step 3 — run_diagnosis:\n"
        "    issue_type : 'Bug'\n"
        "    tone       : 'frustrated'\n"
        "    urgency    : 'high'\n"
        "Step 4 — negative_response: writes an empathetic support reply\n\n"
        "Final State:\n"
        "  { sentiment: 'negative',\n"
        "    diagnosis: { issue_type: 'Bug', tone: 'frustrated', urgency: 'high' },\n"
        "    response:  'Subject: We're Here to Help...' }")

    add_callout(doc, "Key concept — Conditional Edge:",
        "add_conditional_edges(node, router_fn) calls the router after that node "
        "runs and routes to whichever node name the router returns. Two separate "
        "execution paths exist; the graph picks one and follows it to END.")

    section_break(doc)

    # 4.3 Parallel Workflow
    add_heading(doc, "4.3  Parallel Workflow (Fan-out / Fan-in)", 2)
    add_para(doc,
        "Builds an Automated UPSC Essay Evaluation System. The essay is evaluated "
        "across 3 dimensions simultaneously (Language, Analysis, Clarity), then "
        "a final node combines all results into one report with an average score.")

    add_heading(doc, "Flow diagram", 3)
    add_code(doc,
        "              Student Essay\n"
        "                    ↓\n"
        "       ┌────────────┼────────────┐\n"
        "       ↓            ↓            ↓\n"
        "  [Language]   [Analysis]   [Clarity]    ← All 3 run SIMULTANEOUSLY\n"
        "       ↓            ↓            ↓\n"
        "       └────────────┼────────────┘\n"
        "                    ↓\n"
        "           [final_evaluation]            ← Waits for all 3 to finish\n"
        "                    ↓\n"
        "                   END")

    add_heading(doc, "State with reducer", 3)
    add_code(doc,
        "import operator\n"
        "from typing import Annotated\n\n"
        "class UPSCState(TypedDict):\n"
        "    essay             : str\n"
        "    language_feedback : str\n"
        "    analysis_feedback : str\n"
        "    clarity_feedback  : str\n"
        "    overall_feedback  : str\n"
        "    individual_scores : Annotated[list[int], operator.add]  # MERGED\n"
        "    avg_score         : float")

    add_heading(doc, "Fan-out edges (parallel start)", 3)
    add_code(doc,
        "graph.add_edge(START, 'evaluate_language')   # ┐\n"
        "graph.add_edge(START, 'evaluate_analysis')   # ├── Fan-out\n"
        "graph.add_edge(START, 'evaluate_thought')    # ┘\n\n"
        "graph.add_edge('evaluate_language', 'final_evaluation')  # ┐\n"
        "graph.add_edge('evaluate_analysis', 'final_evaluation')  # ├── Fan-in\n"
        "graph.add_edge('evaluate_thought',  'final_evaluation')  # ┘")

    add_heading(doc, "Reducer in action", 3)
    add_code(doc,
        "# All 3 evaluators write to individual_scores simultaneously:\n"
        "evaluate_language  →  [4]\n"
        "evaluate_analysis  →  [4]\n"
        "evaluate_thought   →  [4]\n\n"
        "# operator.add concatenates them:\n"
        "individual_scores = [4, 4, 4]\n\n"
        "# final_evaluation computes:\n"
        "avg_score = sum([4, 4, 4]) / 3  # → 4.0")

    add_heading(doc, "Performance benefit", 3)
    add_table(doc,
        ["Approach", "Time", "Notes"],
        [
            ["Sequential (3 LLM calls)", "~9 seconds", "One call after another"],
            ["Parallel  (3 LLM calls)", "~3 seconds", "All 3 at the same time (3× faster)"],
        ]
    )

    add_callout(doc, "Key concept — Fan-out:",
        "Connecting START to multiple nodes at once triggers parallel execution. "
        "LangGraph launches all branches simultaneously and automatically waits "
        "for all of them before running the fan-in node.")

    section_break(doc)

    # 4.4 Iterative Workflow
    add_heading(doc, "4.4  Iterative Workflow (Loop / Cycle)", 2)
    add_para(doc,
        "Builds an Automated Tweet Generator and Refinement System. A generator "
        "writes a tweet, an evaluator critiques it, and if rejected, an optimizer "
        "rewrites it — looping until approved or the iteration limit is reached.")

    add_heading(doc, "Flow diagram", 3)
    add_code(doc,
        "         Topic\n"
        "           ↓\n"
        "      [generate]          ← Write a funny tweet\n"
        "           ↓\n"
        "      [evaluate]          ← Is it good enough?\n"
        "           ↓\n"
        "    route_evaluation()    ← Decision point\n"
        "       ↓         ↓\n"
        "  approved    needs_improvement\n"
        "       ↓         ↓\n"
        "      END    [optimize]   ← Rewrite based on feedback\n"
        "                 ↓\n"
        "            [evaluate]    ← Re-evaluate (THE LOOP)\n"
        "                 ↓\n"
        "           (repeats until approved OR max iterations reached)")

    add_heading(doc, "State", 3)
    add_code(doc,
        "class TweetState(TypedDict):\n"
        "    topic            : str\n"
        "    tweet            : str                                    # latest version\n"
        "    evaluation       : Literal['approved','needs_improvement']\n"
        "    feedback         : str\n"
        "    iteration        : int                                    # current attempt\n"
        "    max_iteration    : int                                    # loop limit\n"
        "    tweet_history    : Annotated[list[str], operator.add]    # all versions\n"
        "    feedback_history : Annotated[list[str], operator.add]    # all feedback")

    add_heading(doc, "Loop setup", 3)
    add_code(doc,
        "graph.add_edge(START, 'generate')\n"
        "graph.add_edge('generate', 'evaluate')\n"
        "graph.add_conditional_edges('evaluate', route_evaluation,\n"
        "    { 'approved': END, 'needs_improvement': 'optimize' })\n"
        "graph.add_edge('optimize', 'evaluate')   # ← THIS creates the loop")

    add_heading(doc, "Exit condition", 3)
    add_code(doc,
        "def route_evaluation(state: TweetState) -> str:\n"
        "    if state['evaluation'] == 'approved':\n"
        "        return 'approved'            # quality exit\n"
        "    if state['iteration'] >= state['max_iteration']:\n"
        "        return 'approved'            # safety exit (prevent infinite loop)\n"
        "    return 'needs_improvement'       # keep looping")

    add_heading(doc, "History tracking", 3)
    add_code(doc,
        "# After iteration 1: tweet_history = ['original tweet']\n"
        "# After iteration 2: tweet_history = ['original tweet', 'improved v1']\n"
        "# After iteration 3: tweet_history = ['original tweet', 'improved v1', 'v2']\n\n"
        "# operator.add appends each new version to the accumulating list")

    add_heading(doc, "Example", 3)
    add_code(doc,
        "Input: { topic: 'srhberhb', iteration: 1, max_iteration: 5 }\n\n"
        "Iteration 1:\n"
        "  generate  → 'Just discovered that srhberhb is the new secret code for\n"
        "               understanding adulting. Stress, Responsibilities, Hopes,\n"
        "               Breakdowns, Emotions, Regrets, Heartbeats, Breaths. 😂'\n"
        "  evaluate  → evaluation: 'approved'\n"
        "  route     → END  (approved on first try, no optimization needed)\n\n"
        "Harder case (tweet gets rejected):\n"
        "  Iteration 1: generate → evaluate → rejected → optimize\n"
        "  Iteration 2: optimize → evaluate → rejected → optimize\n"
        "  Iteration 3: optimize → evaluate → approved → END")

    add_callout(doc, "Key concept — Graph Cycle:",
        "graph.add_edge('optimize', 'evaluate') points back to an earlier node, "
        "creating a cycle. LangGraph supports cycles natively. The safety exit "
        "via max_iteration prevents infinite loops when the critic is too strict.")

    section_break(doc)

    # ── SECTION 5 — Persistence ───────────────────────────────────────────────
    add_heading(doc, "5. Persistence & Memory", 1)
    add_para(doc,
        "LangGraph can save graph state after every node execution using a "
        "checkpointer. This enables: state inspection, multi-user conversations "
        "via thread IDs, time-travel debugging, and fault-tolerant resumption "
        "after crashes — all with minimal additional code.")

    # 5.1 Basic Persistence
    add_heading(doc, "5.1  Basic Checkpointing", 2)
    add_code(doc,
        "from langgraph.checkpoint.memory import MemorySaver\n\n"
        "checkpointer = MemorySaver()               # in-memory storage\n"
        "workflow = graph.compile(checkpointer=checkpointer)\n\n"
        "# Every node completion automatically creates a snapshot\n"
        "# No extra code needed — attach at compile time and it's active")

    add_heading(doc, "What gets saved at each step", 3)
    add_code(doc,
        "config = {'configurable': {'thread_id': '1'}}\n"
        "workflow.invoke({'topic': 'pizza'}, config=config)\n\n"
        "# Snapshots saved:\n"
        "# Step -1 : { }                            ← before anything runs\n"
        "# Step  0 : { topic: 'pizza' }             ← after input, before first node\n"
        "# Step  1 : { topic, joke }                ← after generate_joke\n"
        "# Step  2 : { topic, joke, explanation }   ← after generate_explanation")

    add_heading(doc, "Inspecting state", 3)
    add_code(doc,
        "# Get the latest state for a thread:\n"
        "latest = workflow.get_state(config)\n\n"
        "# Get all snapshots (newest first):\n"
        "history = list(workflow.get_state_history(config))\n"
        "for snapshot in history:\n"
        "    print(snapshot.config['configurable']['checkpoint_id'], snapshot.values)")

    # 5.2 Multiple Threads
    add_heading(doc, "5.2  Multiple Threads (Multi-User)", 2)
    add_para(doc,
        "Each unique thread_id has its own completely isolated state. This means "
        "multiple users can run the same workflow simultaneously without interfering.")
    add_code(doc,
        "config1 = {'configurable': {'thread_id': '1'}}   # User A\n"
        "config2 = {'configurable': {'thread_id': '2'}}   # User B\n\n"
        "workflow.invoke({'topic': 'pizza'}, config=config1)\n"
        "workflow.invoke({'topic': 'pasta'}, config=config2)\n\n"
        "# Thread 1 state: joke about pizza\n"
        "# Thread 2 state: joke about pasta\n"
        "# Neither can see the other's data")

    add_callout(doc, "Real-world use:",
        "thread_id maps naturally to a user session ID or chat conversation ID. "
        "Each user gets their own isolated memory. Use a database-backed "
        "checkpointer (e.g. SqliteSaver) for production to persist across restarts.")

    # 5.3 Time Travel
    add_heading(doc, "5.3  Time Travel", 2)
    add_para(doc,
        "You can jump back to any past checkpoint and re-run the workflow from "
        "that exact point, creating a new branch of execution history while "
        "keeping the original history intact.")
    add_code(doc,
        "# Get all history for thread '1'\n"
        "history = list(workflow.get_state_history(config))\n\n"
        "# Pick an earlier checkpoint (e.g. step 0 — only topic in state)\n"
        "past_checkpoint_id = history[-1].config['configurable']['checkpoint_id']\n\n"
        "# Re-run from that point\n"
        "workflow.invoke(None, {\n"
        "    'configurable': {\n"
        "        'thread_id': '1',\n"
        "        'checkpoint_id': past_checkpoint_id\n"
        "    }\n"
        "})\n"
        "# None = 'use state from checkpoint, don't add new input'\n"
        "# The graph generates a completely new joke from the same starting state")

    # 5.4 Fault Tolerance
    add_heading(doc, "5.4  Fault Tolerance", 2)
    add_para(doc,
        "If a workflow crashes mid-execution, it can be resumed from the last "
        "saved checkpoint without re-running already-completed steps.")

    add_code(doc,
        "# Simulate a crash: step_2 hangs for 1000 seconds\n"
        "def step_2(state):\n"
        "    time.sleep(1000)   # ← simulate crash / freeze\n\n"
        "# Run 1 — crashes during step_2:\n"
        "#   ✅ step_1 completes → state saved: { step1: 'done' }\n"
        "#   ⏳ step_2 starts → manually interrupted (crash)\n"
        "#   ❌ Workflow stops. step_2 and step_3 never finish.\n\n"
        "# Run 2 — resume with same thread_id:\n"
        "graph.invoke(None, config={'configurable': {'thread_id': 'thread-1'}})\n"
        "#   LangGraph sees saved checkpoint → step_1 already done → SKIPS it\n"
        "#   ⏳ step_2 runs again\n"
        "#   ✅ step_3 completes\n"
        "#   Final: { input: 'start', step1: 'done', step2: 'done' }")

    # 5.5 Summary table
    add_heading(doc, "5.5  Persistence Feature Summary", 2)
    add_table(doc,
        ["Feature", "How It Works", "Real-World Use"],
        [
            ["Basic Checkpointing", "MemorySaver saves state after every node automatically", "Audit trail, debugging"],
            ["Multiple Threads", "Each thread_id = isolated state", "Multi-user chat sessions"],
            ["get_state()", "Fetch latest snapshot for a thread", "Show current progress"],
            ["get_state_history()", "Fetch all snapshots for a thread", "Full execution history"],
            ["Time Travel", "Re-run from any past checkpoint_id", "A/B testing, replaying experiments"],
            ["Fault Tolerance", "Resume from last saved checkpoint after a crash", "Crash recovery, expensive API retries"],
        ]
    )

    section_break(doc)

    # ── SECTION 6 — Tools ─────────────────────────────────────────────────────
    add_heading(doc, "6. Tool-Augmented Agents", 1)
    add_para(doc,
        "LangGraph can give your LLM access to external tools — Python execution, "
        "web search, live data APIs — and manage the tool-call/response loop automatically. "
        "The LLM decides when to call a tool; LangGraph executes it and returns the "
        "result to the LLM for a final response.")

    add_heading(doc, "6.1  Architecture", 2)
    add_code(doc,
        "┌─────────┐    always    ┌───────────┐\n"
        "│  START  │ ──────────► │ chat_node │\n"
        "└─────────┘             └─────┬─────┘\n"
        "                              │\n"
        "                  tools_condition (conditional edge)\n"
        "                     ┌────────┴────────┐\n"
        "                tool │                 │ no tool\n"
        "                call │                 │ needed\n"
        "                     ▼                 ▼\n"
        "                ┌─────────┐         ┌─────┐\n"
        "                │  tools  │         │ END │\n"
        "                └────┬────┘         └─────┘\n"
        "                     │\n"
        "                     └──────────► chat_node  (loop back)")

    add_heading(doc, "6.2  Tool Definitions", 2)
    add_code(doc,
        "from langchain_core.tools import tool\n"
        "from langchain_community.tools import DuckDuckGoSearchRun\n\n"
        "# Tool 1 — Web search (no API key required)\n"
        "search_tool = DuckDuckGoSearchRun(region='us-en')\n\n"
        "# Tool 2 — Python execution (sandboxed)\n"
        "@tool\n"
        "def python_repl(code: str) -> dict:\n"
        "    \"\"\"Execute Python code. Assign answer to a variable called 'result'.\"\"\"\n"
        "    local_vars = {}          # isolated scope — no access to globals\n"
        "    try:\n"
        "        exec(code, {}, local_vars)\n"
        "        return {'output': local_vars.get('result', 'No result variable found')}\n"
        "    except Exception as e:\n"
        "        return {'error': str(e)}\n\n"
        "# Tool 3 — Live stock price via Alpha Vantage\n"
        "@tool\n"
        "def get_stock_price(symbol: str) -> dict:\n"
        "    \"\"\"Fetch latest stock quote. Pass a ticker like 'AAPL' or 'TSLA'.\"\"\"\n"
        "    url = (f'https://www.alphavantage.co/query'\n"
        "           f'?function=GLOBAL_QUOTE&symbol={symbol}&apikey=YOUR_KEY')\n"
        "    return requests.get(url).json()")

    add_heading(doc, "6.3  Binding Tools to the LLM", 2)
    add_code(doc,
        "tools = [get_stock_price, search_tool, python_repl]\n"
        "llm_with_tools = llm.bind_tools(tools)\n\n"
        "# bind_tools() injects tool schemas (name, description, parameters)\n"
        "# into every request so the LLM knows what tools exist and how to call them.\n"
        "# The LLM does NOT execute tools — it only emits structured tool-call objects.\n"
        "# Actual execution happens in ToolNode.")

    add_heading(doc, "6.4  State and Nodes", 2)
    add_code(doc,
        "from langgraph.graph.message import add_messages\n\n"
        "class ChatState(TypedDict):\n"
        "    messages: Annotated[list[BaseMessage], add_messages]  # append-only\n\n"
        "def chat_node(state: ChatState):\n"
        "    return {'messages': [llm_with_tools.invoke(state['messages'])]}\n\n"
        "tool_node = ToolNode(tools)  # executes whatever tool the LLM requested")

    add_heading(doc, "6.5  Graph Setup", 2)
    add_code(doc,
        "graph = StateGraph(ChatState)\n"
        "graph.add_node('chat_node', chat_node)\n"
        "graph.add_node('tools', tool_node)\n\n"
        "graph.add_edge(START, 'chat_node')\n"
        "graph.add_conditional_edges('chat_node', tools_condition)  # built-in router\n"
        "graph.add_edge('tools', 'chat_node')   # loop back with tool results\n\n"
        "chatbot = graph.compile()")

    add_heading(doc, "6.6  tools_condition Router", 2)
    add_table(doc,
        ["LLM output", "tools_condition returns", "Next node"],
        [
            ["Has tool_calls in last message", "'tools'", "ToolNode executes the tool"],
            ["No tool_calls (text reply)", "END", "Workflow finishes"],
        ]
    )

    add_heading(doc, "6.7  Multi-Step Tool Chaining Example", 2)
    add_code(doc,
        "# User: 'Find the stock price of Apple then calculate the cost of 50 shares.'\n\n"
        "# Flow:\n"
        "# START → chat_node                     (LLM decides: need stock price first)\n"
        "#       → tools (get_stock_price)        (fetches $227.76)\n"
        "#       → chat_node                     (LLM decides: now calculate 50 × price)\n"
        "#       → tools (python_repl)            (exec: result = 50 * 227.76)\n"
        "#       → chat_node                     (LLM forms final answer)\n"
        "#       → END\n\n"
        "messages = [HumanMessage(\n"
        "    'Find stock price of Apple then calculate cost of 50 shares')]\n"
        "result = chatbot.invoke({'messages': messages})\n"
        "print(result['messages'][-1].content)\n"
        "# → 'The current price of Apple (AAPL) is $227.76. The cost of 50 shares\n"
        "#    would be $11,388.00.'")

    section_break(doc)

    # ── SECTION 7 — Streaming ─────────────────────────────────────────────────
    add_heading(doc, "7. Streaming", 1)
    add_para(doc,
        "Instead of waiting for the full response before displaying anything, "
        "LangGraph's stream_mode='messages' yields each token as it is produced, "
        "enabling real-time output similar to ChatGPT's typewriter effect.")

    add_heading(doc, "7.1  Chunk Types", 2)
    add_table(doc,
        ["Chunk Type", "When it appears", "What it contains"],
        [
            ["AIMessageChunk", "LLM is generating a response", "Text tokens OR tool-call JSON (partial)"],
            ["ToolMessage", "After a tool executes", "The tool's return value"],
        ]
    )

    add_heading(doc, "7.2  Full Streaming Loop with Filter Logic", 2)
    add_code(doc,
        "from langchain_core.messages import AIMessageChunk, ToolMessage\n\n"
        "messages = [HumanMessage(content='What is the stock price of Apple?')]\n\n"
        "for message_chunk, metadata in chatbot.stream(\n"
        "        {'messages': messages},\n"
        "        stream_mode='messages'):\n\n"
        "    if isinstance(message_chunk, AIMessageChunk):\n"
        "        if message_chunk.tool_call_chunks:\n"
        "            continue          # skip — raw tool-call JSON, not useful to display\n"
        "        if message_chunk.content:\n"
        "            print(message_chunk.content, end='', flush=True)  # token by token\n\n"
        "    elif isinstance(message_chunk, ToolMessage):\n"
        "        print(f'\\n[Tool: {message_chunk.name}]\\n')")

    add_heading(doc, "7.3  Filter Logic Explained", 2)
    add_table(doc,
        ["Condition", "Why", "Action"],
        [
            ["tool_call_chunks is non-empty", "LLM is building a tool-call in JSON — raw tokens, not readable", "Skip (continue)"],
            ["message_chunk.content is non-empty", "LLM is writing the text reply", "Print token"],
            ["isinstance(chunk, ToolMessage)", "A tool finished executing", "Print tool name + result"],
        ]
    )

    add_heading(doc, "7.4  Sample Output", 2)
    add_code(doc,
        "# User: 'What is the stock price of Apple?'\n\n"
        "[Tool: get_stock_price]          # ← tool ran, result available\n\n"
        "The current stock price of       # ← LLM final answer, streamed\n"
        "Apple (AAPL) is $227.76.         #   token by token")

    add_callout(doc, "Key point:",
        "end='' prevents newlines between tokens so the response prints as a "
        "continuous stream. The metadata dict contains langgraph_node (which node "
        "produced the chunk) for finer-grained filtering if needed.")

    section_break(doc)

    # ── SECTION 8 — RAG ───────────────────────────────────────────────────────
    add_heading(doc, "8. Retrieval-Augmented Generation (RAG)", 1)
    add_para(doc,
        "RAG extends the tools agent pattern by giving the LLM access to a "
        "document retriever as a tool. Instead of relying on training knowledge, "
        "the LLM can fetch relevant passages from your own documents at query time "
        "and use them as grounded context for its answer.")

    add_heading(doc, "8.1  Problem RAG Solves", 2)
    add_para(doc,
        "LLMs have a knowledge cutoff and cannot access private documents. Asking "
        "a general-purpose LLM about the contents of your own PDF will result in "
        "hallucination or 'I don't know'. RAG fixes this by pre-processing the "
        "document into a searchable vector index and retrieving relevant chunks at query time.")

    add_heading(doc, "8.2  Pipeline Architecture", 2)
    add_code(doc,
        "PDF File\n"
        "   |\n"
        "   v\n"
        "PyPDFLoader          — loads raw pages from the PDF\n"
        "   |\n"
        "   v\n"
        "RecursiveCharacterTextSplitter  — splits pages into small chunks\n"
        "   |\n"
        "   v\n"
        "OpenAIEmbeddings     — converts each chunk into a high-dimensional vector\n"
        "   |\n"
        "   v\n"
        "FAISS Vector Store   — stores and indexes all vectors locally (no external DB)\n"
        "   |\n"
        "   v\n"
        "Retriever            — given a query, finds top-K most similar chunks\n\n"
        "At runtime:\n"
        "  START → chat_node ──(needs info?)──► tools (rag_tool)\n"
        "    ▲                                         |\n"
        "    |_______retrieved context________________|\n"
        "    |\n"
        "    v\n"
        "  END  (final answer returned to user)")

    add_heading(doc, "8.3  Components", 2)
    add_table(doc,
        ["Component", "Library", "Parameters / Details"],
        [
            ["PyPDFLoader", "langchain_community", "Reads PDF page by page; each page → Document object"],
            ["RecursiveCharacterTextSplitter", "langchain_text_splitters", "chunk_size=1000, chunk_overlap=200; 392 pages → 973 chunks"],
            ["OpenAIEmbeddings", "langchain_openai", "Model: text-embedding-3-small; semantic similarity search"],
            ["FAISS", "langchain_community", "Local in-memory vector DB; no external service needed"],
            ["Retriever", "FAISS.as_retriever()", "search_type='similarity', k=4; returns top 4 chunks"],
            ["rag_tool", "@tool decorator", "Wraps retriever; LLM calls it when it needs document info"],
            ["ChatOpenAI", "langchain_openai", "gpt-4o-mini; cost-efficient for document Q&A"],
        ]
    )

    add_heading(doc, "8.4  Component Code", 2)
    add_code(doc,
        "from langchain_community.document_loaders import PyPDFLoader\n"
        "from langchain_text_splitters import RecursiveCharacterTextSplitter\n"
        "from langchain_openai import OpenAIEmbeddings\n"
        "from langchain_community.vectorstores import FAISS\n"
        "from langchain_core.tools import tool\n\n"
        "# Step 1: Load PDF\n"
        "loader = PyPDFLoader('intro-to-ml.pdf')\n"
        "pages  = loader.load()           # 392 Document objects\n\n"
        "# Step 2: Split into chunks\n"
        "splitter = RecursiveCharacterTextSplitter(chunk_size=1000, chunk_overlap=200)\n"
        "chunks   = splitter.split_documents(pages)  # 973 chunks\n\n"
        "# Step 3: Embed and store\n"
        "embeddings   = OpenAIEmbeddings(model='text-embedding-3-small')\n"
        "vector_store = FAISS.from_documents(chunks, embeddings)\n"
        "retriever    = vector_store.as_retriever(search_type='similarity', k=4)\n\n"
        "# Step 4: Wrap as a tool\n"
        "@tool\n"
        "def rag_tool(query: str) -> dict:\n"
        "    \"\"\"Search the PDF for relevant information about the query.\"\"\"\n"
        "    docs = retriever.invoke(query)\n"
        "    return {\n"
        "        'query'    : query,\n"
        "        'context'  : [d.page_content for d in docs],\n"
        "        'metadata' : [d.metadata for d in docs]   # includes page numbers\n"
        "    }")

    add_heading(doc, "8.5  Step-by-Step Runtime Flow", 2)
    add_code(doc,
        "Step 1 — Indexing (runs ONCE at startup)\n"
        "  PDF → 973 chunks → embedded → stored in FAISS\n\n"
        "Step 2 — User asks: 'Explain how to find the ideal K in KNN'\n"
        "  HumanMessage added to state\n\n"
        "Step 3 — chat_node (first pass)\n"
        "  LLM receives the question\n"
        "  Decides: 'I need the PDF' → emits tool call for rag_tool\n\n"
        "Step 4 — tools node (rag_tool executes)\n"
        "  Query encoded into vector\n"
        "  FAISS finds top 4 similar chunks\n"
        "  Returns chunk texts + page metadata\n\n"
        "Step 5 — chat_node (second pass)\n"
        "  LLM has retrieved context in message history\n"
        "  Generates grounded answer from PDF content\n\n"
        "Step 6 — END\n"
        "  Final answer returned to user")

    add_heading(doc, "8.6  Example Interaction", 2)
    add_code(doc,
        "User: 'Using the pdf notes, explain how to find the ideal value of K in KNN'\n\n"
        "Flow:\n"
        "  chat_node → calls rag_tool with query about KNN / K value\n"
        "  rag_tool  → retrieves 4 relevant chunks from the PDF\n"
        "  chat_node → reads chunks, writes structured answer:\n\n"
        "Bot answer covers:\n"
        "  - What K means in KNN (number of nearest neighbours)\n"
        "  - Overfitting vs underfitting trade-off (small K = overfit, large K = underfit)\n"
        "  - Using cross-validation to pick the optimal K\n"
        "  - Odd vs even K for tie-breaking in classification\n"
        "  - Empirical testing: plot error rate vs K and pick the elbow point")

    add_heading(doc, "8.7  Key Design Decisions", 2)
    add_table(doc,
        ["Decision", "Choice", "Why"],
        [
            ["LLM", "gpt-4o-mini", "Cost-efficient while capable enough for document Q&A"],
            ["Embedding model", "text-embedding-3-small", "Good quality/cost balance for 973 chunks"],
            ["chunk_overlap", "200 characters", "Prevents losing context at chunk boundaries"],
            ["k (chunks returned)", "4", "Enough context without overloading the prompt"],
            ["Vector store", "FAISS (local)", "No external DB needed; runs fully offline"],
            ["Tool loop", "tools → chat_node", "LLM can call rag_tool multiple times if needed"],
        ]
    )

    section_break(doc)

    # ── SECTION 9 — Human-in-the-Loop ────────────────────────────────────────
    add_heading(doc, "9. Human-in-the-Loop (HITL)", 1)
    add_para(doc,
        "Human-in-the-Loop (HITL) allows an autonomous agent to PAUSE at a "
        "sensitive action, ask a human for approval, and only continue once a "
        "decision is received. LangGraph implements this via the interrupt() "
        "function and the Command(resume=...) mechanism.")

    add_heading(doc, "9.1  The Problem", 2)
    add_para(doc,
        "Autonomous AI agents can take real-world actions (placing orders, "
        "executing arbitrary code) without human oversight. HITL solves this by "
        "introducing a 'pause and ask' gate: the agent reasons freely, but for "
        "sensitive actions, it stops and waits for explicit human approval.")

    add_heading(doc, "9.2  The interrupt() Mechanism", 2)
    add_code(doc,
        "from langgraph.types import interrupt, Command\n\n"
        "@tool\n"
        "def purchase_stock(symbol: str, quantity: int) -> dict:\n"
        "    # Graph PAUSES here — control returns to the caller\n"
        "    decision = interrupt(f'Approve buying {quantity} shares of {symbol}? (yes/no)')\n\n"
        "    if isinstance(decision, str) and decision.lower() == 'yes':\n"
        "        return {\n"
        "            'status' : 'success',\n"
        "            'message': f'Purchase order placed for {quantity} shares of {symbol}.',\n"
        "            'symbol' : symbol,\n"
        "            'quantity': quantity,\n"
        "        }\n"
        "    return {'status': 'cancelled', 'message': 'Purchase declined by human.'}")

    add_callout(doc, "Important:",
        "interrupt() does NOT raise an exception. It pauses the graph and returns "
        "control to the caller. The saved checkpoint preserves the graph state "
        "exactly where it paused. The graph resumes when Command(resume=value) is passed.")

    add_heading(doc, "9.3  HITL-Protected python_repl", 2)
    add_code(doc,
        "@tool\n"
        "def python_repl(code: str) -> dict:\n"
        "    \"\"\"Execute Python code — requires human approval first.\"\"\"\n"
        "    local_vars = {}\n"
        "    decision = interrupt('Do you want to execute this code? (yes/no)')\n\n"
        "    if isinstance(decision, str) and decision.lower() == 'yes':\n"
        "        try:\n"
        "            exec(code, {}, local_vars)\n"
        "            return {'output': local_vars.get('result', 'No result variable.')}\n"
        "        except Exception as e:\n"
        "            return {'error': str(e)}\n"
        "    return {'message': 'Code execution declined by human.'}")

    add_heading(doc, "9.4  Interrupt / Resume Lifecycle", 2)
    add_code(doc,
        "# STEP 1 — Initial invoke (may hit an interrupt)\n"
        "config = {'configurable': {'thread_id': '2'}}\n"
        "state  = {'messages': [HumanMessage(content=user_input)]}\n"
        "result = chatbot.invoke(state, config=config)\n\n"
        "# If a tool called interrupt(), result contains:\n"
        "# { '__interrupt__': [Interrupt(value='Approve buying 100 shares of AAPL? ...')],\n"
        "#   'messages': [...] }\n\n"
        "# STEP 2 — Detect interrupt and ask human\n"
        "interrupts = result.get('__interrupt__', [])\n"
        "if interrupts:\n"
        "    print(f'HITL: {interrupts[0].value}')\n"
        "    decision = input('Your decision: ').strip().lower()\n\n"
        "# STEP 3 — Resume with human decision\n"
        "result = chatbot.invoke(Command(resume=decision), config=config)\n"
        "# Command(resume='yes') injects 'yes' back where interrupt() paused\n\n"
        "# STEP 4 — Handle multiple interrupts in a while loop\n"
        "while True:\n"
        "    interrupts = result.get('__interrupt__', [])\n"
        "    if not interrupts:\n"
        "        break\n"
        "    print(f'HITL: {interrupts[0].value}')\n"
        "    decision = input('Your decision: ').strip().lower()\n"
        "    result   = chatbot.invoke(Command(resume=decision), config=config)")

    add_heading(doc, "9.5  Graph Setup", 2)
    add_code(doc,
        "from langgraph.checkpoint.memory import MemorySaver\n\n"
        "memory = MemorySaver()   # required — saves state at interrupt point\n\n"
        "graph = StateGraph(ChatState)\n"
        "graph.add_node('chat_node', chat_node)\n"
        "graph.add_node('tools', tool_node)\n"
        "graph.add_edge(START, 'chat_node')\n"
        "graph.add_conditional_edges('chat_node', tools_condition)\n"
        "graph.add_edge('tools', 'chat_node')\n\n"
        "chatbot = graph.compile(checkpointer=memory)  # checkpointer is MANDATORY for HITL")

    add_heading(doc, "9.6  Sample Terminal Output", 2)
    add_code(doc,
        "You: purchase 150 shares of apple, if price < 100 dollars\n\n"
        "[Calling Tool: get_stock_price] args: {'symbol': 'AAPL'}\n"
        "[Tool Result: get_stock_price] {'Global Quote': {'05. price': '274.23', ...}}\n\n"
        "Bot: The current price of Apple (AAPL) is $274.23, above your $100 threshold.\n"
        "     I will not proceed with the purchase.\n\n"
        "---\n\n"
        "You: purchase 100 shares if price < 500 dollars\n\n"
        "[Calling Tool: get_stock_price] args: {'symbol': 'AAPL'}\n"
        "[Tool Result: get_stock_price] {'05. price': '274.23'}\n\n"
        "[Calling Tool: purchase_stock] args: {'symbol': 'AAPL', 'quantity': 100}\n\n"
        "HITL: Approve buying 100 shares of AAPL? (yes/no)\n"
        "Your decision: yes\n\n"
        "[Tool Result: purchase_stock] {'status': 'success', 'message': 'Purchase order\n"
        "                               placed for 100 shares of AAPL.'}\n\n"
        "Bot: Apple (AAPL) at $274.23 is under $500. Order placed for 100 shares.")

    section_break(doc)

    # ── SECTION 10 — Memory ───────────────────────────────────────────────────
    add_heading(doc, "10. Memory Management", 1)
    add_para(doc,
        "Memory in LangGraph means persisting the conversation history and graph "
        "state across multiple invocations. The same checkpointer that enables "
        "persistence also enables memory — the LLM receives the full message "
        "history in every turn, giving it context about what was said before.")

    add_heading(doc, "10.1  How Memory Works", 2)
    add_para(doc,
        "The ChatState's messages field uses the add_messages reducer, which "
        "appends new messages instead of overwriting. Combined with a checkpointer, "
        "this means the full conversation history is saved and reloaded on every turn.")
    add_code(doc,
        "class ChatState(TypedDict):\n"
        "    messages: Annotated[list[BaseMessage], add_messages]\n"
        "#                                          ^^^^^^^^^^^^\n"
        "#                                          Reducer: append-only")

    add_heading(doc, "10.2  Thread-Based Memory", 2)
    add_code(doc,
        "memory = MemorySaver()\n"
        "chatbot = graph.compile(checkpointer=memory)\n\n"
        "config = {'configurable': {'thread_id': 'user_123'}}\n\n"
        "# Turn 1\n"
        "chatbot.invoke({'messages': [HumanMessage('My name is Alice')]}, config=config)\n\n"
        "# Turn 2 — LLM remembers from Turn 1\n"
        "result = chatbot.invoke(\n"
        "    {'messages': [HumanMessage('What is my name?')]}, config=config)\n"
        "print(result['messages'][-1].content)\n"
        "# → 'Your name is Alice.'")

    add_heading(doc, "10.3  MemorySaver vs Persistent Database", 2)
    add_table(doc,
        ["Aspect", "MemorySaver (in-memory)", "SqliteSaver / PostgresSaver"],
        [
            ["Storage", "RAM — lost on restart", "Disk/DB — survives restarts"],
            ["Setup", "MemorySaver() — no config", "Connection string required"],
            ["Use case", "Development, testing, demos", "Production, long-running sessions"],
            ["Multi-process", "No — single process only", "Yes — shared across workers"],
            ["Import", "from langgraph.checkpoint.memory import MemorySaver", "from langgraph.checkpoint.sqlite import SqliteSaver"],
        ]
    )

    add_heading(doc, "10.4  Switching to SQLite for Production", 2)
    add_code(doc,
        "from langgraph.checkpoint.sqlite import SqliteSaver\n\n"
        "# Persistent SQLite database — survives restarts\n"
        "memory = SqliteSaver.from_conn_string('checkpoints.db')\n"
        "chatbot = graph.compile(checkpointer=memory)\n\n"
        "# All other code stays the same — just swap the checkpointer")

    add_heading(doc, "10.5  Key Patterns", 2)
    add_table(doc,
        ["Pattern", "Code", "Effect"],
        [
            ["New conversation", "thread_id = str(uuid.uuid4())", "Fresh isolated memory"],
            ["Continue conversation", "Same thread_id across invocations", "LLM sees all prior messages"],
            ["Inspect memory", "chatbot.get_state(config).values['messages']", "Read current message list"],
            ["Clear memory", "New thread_id", "Start fresh without deleting"],
        ]
    )

    section_break(doc)

    # ── APPENDIX ──────────────────────────────────────────────────────────────
    add_heading(doc, "Appendix: Workflow Pattern Comparison", 1)
    add_table(doc,
        ["Workflow", "Pattern", "Key LangGraph Feature", "Notebook"],
        [
            ["Simple LLM", "Linear", "StateGraph basics (node + edge)", "simple_llm_workflow.ipynb"],
            ["Conditional", "Branching", "add_conditional_edges (if/else flow)", "conditional_workflow.ipynb"],
            ["Parallel", "Fan-out / Fan-in", "Multiple edges from START + operator.add", "parallel_workflow.ipynb"],
            ["Iterative", "Loop / Cycle", "Graph cycle + exit condition safety limit", "iterative_workflow.ipynb"],
            ["Persistence", "Stateful memory", "InMemorySaver checkpointer + thread_id", "persistence.ipynb"],
            ["Tools Agent", "Tool use loop", "ToolNode + tools_condition + bind_tools()", "tools.ipynb"],
            ["Streaming", "Real-time output", "stream_mode='messages' + AIMessageChunk", "tools.ipynb"],
            ["RAG", "Document retrieval", "FAISS + rag_tool + tools_condition", "rag.ipynb"],
            ["HITL", "Human approval gate", "interrupt() + Command(resume=...) + MemorySaver", "human_in_loop.ipynb"],
        ]
    )

    # Save
    doc.save(DOC_PATH)
    print(f"✅ Saved enhanced document: {DOC_PATH}")
    print(f"   Sections: 1-10 + Appendix")
    print(f"   Content: code blocks, flow diagrams, tables, examples")


if __name__ == "__main__":
    build_document()
