"""
PageIndex Q&A — Streamlit App
================================
Implements the true PageIndex technique (VectifyAI / pageindex.ai):

  STEP 1 — Build:   Parse document → hierarchical tree of sections (no chunking)
  STEP 2 — Search:  Send TREE STRUCTURE (titles + summaries) to LLM → LLM reasons
                    which node_ids are relevant (no vectors, no embeddings)
  STEP 3 — Answer:  Fetch full text of chosen nodes → LLM writes final answer

No vector DB. No embeddings. No RAG chunking.
Just: Document → Tree → LLM reasoning → Answer
"""

import streamlit as st
import json
import re
import io
import hashlib
from groq import Groq

try:
    from pypdf import PdfReader
    PDF_OK = True
except ImportError:
    PDF_OK = False

try:
    import docx as python_docx
    DOCX_OK = True
except ImportError:
    DOCX_OK = False

# ── Page config ───────────────────────────────────────────────
st.set_page_config(
    page_title="PageIndex Q&A",
    page_icon="📑",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ── Light CSS ─────────────────────────────────────────────────
st.markdown("""
<style>
/* ── Base ── */
.stApp { background:#f7f8fc; color:#1e1e2e; font-family:'Inter',sans-serif; }
section[data-testid="stSidebar"] { background:#ffffff; border-right:1px solid #e4e7f0; }

/* ── Cards ── */
.card {
    background:#ffffff; border:1px solid #e4e7f0;
    border-radius:14px; padding:20px 24px;
    margin-bottom:14px; box-shadow:0 1px 4px rgba(0,0,0,0.05);
}

/* ── Section label ── */
.label {
    font-size:10px; font-weight:700; letter-spacing:2.5px;
    text-transform:uppercase; color:#6366f1;
    margin-bottom:10px; padding-bottom:6px;
    border-bottom:2px solid #e0e7ff;
    display:block;
}

/* ── Tree nodes ── */
.node-h1 {
    background:#eff6ff; border-left:4px solid #3b82f6;
    border-radius:0 8px 8px 0; padding:10px 16px;
    margin:5px 0; color:#1e40af; font-weight:600; font-size:14px;
}
.node-h2 {
    background:#f5f3ff; border-left:4px solid #8b5cf6;
    border-radius:0 8px 8px 0; padding:8px 16px;
    margin:3px 0 3px 22px; color:#5b21b6; font-size:13px;
}
.node-h3 {
    background:#fdf4ff; border-left:3px solid #c084fc;
    border-radius:0 6px 6px 0; padding:6px 14px;
    margin:2px 0 2px 44px; color:#7e22ce; font-size:12px;
}
.node-selected {
    outline:2px solid #22c55e !important;
    background:#f0fdf4 !important;
}
.node-id {
    float:right; font-size:10px; opacity:0.5;
    font-family:monospace; font-weight:400;
}
.node-summary {
    font-size:11px; color:#6b7280; margin-top:4px; font-style:italic;
}

/* ── Chat bubbles ── */
.bubble-user {
    background:#eff6ff; border:1px solid #bfdbfe;
    border-radius:14px 14px 4px 14px; padding:12px 16px;
    margin:10px 0; color:#1e3a5f; font-size:14px;
    max-width:75%; margin-left:auto;
}
.bubble-bot {
    background:#ffffff; border:1px solid #e4e7f0;
    border-radius:14px 14px 14px 4px; padding:16px 20px;
    margin:10px 0; color:#1e1e2e; font-size:14px;
    box-shadow:0 1px 4px rgba(0,0,0,0.06); max-width:85%;
}
.bubble-thinking {
    background:#fffbeb; border:1px solid #fde68a;
    border-radius:10px; padding:10px 14px;
    margin:6px 0; font-size:12px; color:#78350f;
    font-family:monospace;
}

/* ── Source chips ── */
.chip-section {
    display:inline-block; background:#eff6ff; border:1px solid #bfdbfe;
    border-radius:20px; padding:3px 12px; font-size:11px;
    color:#1e40af; margin:2px 3px; font-weight:500;
}
.chip-node {
    display:inline-block; background:#f0fdf4; border:1px solid #bbf7d0;
    border-radius:20px; padding:3px 12px; font-size:11px;
    color:#166534; margin:2px 3px; font-weight:500; font-family:monospace;
}

/* ── Steps ── */
.step-badge {
    display:inline-block; background:#6366f1; color:#fff;
    border-radius:50%; width:22px; height:22px; line-height:22px;
    text-align:center; font-size:11px; font-weight:700;
    margin-right:8px; vertical-align:middle;
}
.step-row {
    display:flex; align-items:flex-start; gap:10px;
    padding:8px 0; border-bottom:1px solid #f1f5f9;
    font-size:13px; color:#374151;
}

/* ── Stat box ── */
.stat { background:#fff; border:1px solid #e4e7f0; border-radius:10px;
        padding:14px; text-align:center; }
.stat-n { font-size:26px; font-weight:700; color:#6366f1; }
.stat-l { font-size:11px; color:#6b7280; margin-top:2px; }

/* ── Tabs ── */
.stTabs [data-baseweb="tab-list"] { background:#f1f5f9; border-radius:10px; padding:4px; gap:4px; }
.stTabs [data-baseweb="tab"]      { border-radius:8px; color:#64748b; }
.stTabs [aria-selected="true"]    { background:#fff !important; color:#6366f1 !important;
                                     font-weight:600; box-shadow:0 1px 3px rgba(0,0,0,0.1); }

/* ── Input ── */
.stTextInput>div>div>input { border-radius:8px; border:1.5px solid #e2e8f0; }
.stTextInput>div>div>input:focus { border-color:#6366f1; }
</style>
""", unsafe_allow_html=True)


# ─────────────────────────────────────────────────────────────
# SESSION STATE
# ─────────────────────────────────────────────────────────────
for k, v in {"tree": None, "filename": None, "history": [], "doc_id": None}.items():
    if k not in st.session_state:
        st.session_state[k] = v


# ─────────────────────────────────────────────────────────────
# TEXT EXTRACTION
# ─────────────────────────────────────────────────────────────
def extract_text(file) -> str:
    name = file.name.lower()
    raw  = file.read()

    if name.endswith((".txt", ".md")):
        return raw.decode("utf-8", errors="ignore")

    if name.endswith(".pdf"):
        if not PDF_OK:
            st.error("Run: pip install pypdf")
            return ""
        reader = PdfReader(io.BytesIO(raw))
        pages  = []
        for i, page in enumerate(reader.pages):
            t = page.extract_text() or ""
            if t.strip():
                pages.append(f"[Page {i+1}]\n{t.strip()}")
        return "\n\n".join(pages)

    if name.endswith(".docx"):
        if not DOCX_OK:
            st.error("Run: pip install python-docx")
            return ""
        doc = python_docx.Document(io.BytesIO(raw))
        out = []
        for p in doc.paragraphs:
            if not p.text.strip(): continue
            s = p.style.name
            if   s.startswith("Heading 1"): out.append(f"# {p.text}")
            elif s.startswith("Heading 2"): out.append(f"## {p.text}")
            elif s.startswith("Heading 3"): out.append(f"### {p.text}")
            else: out.append(p.text)
        return "\n\n".join(out)

    return raw.decode("utf-8", errors="ignore")


# ─────────────────────────────────────────────────────────────
# STEP 1 — BUILD PAGE INDEX TREE
# Uses Groq to generate a summary for each section node
# ─────────────────────────────────────────────────────────────
def build_tree(text: str, filename: str, client: Groq) -> dict:
    """
    Parse document into a flat section list, then ask Groq to write
    a one-line summary for each section. Returns the full tree dict.
    """
    lines = text.split("\n")

    # ── Parse sections from headings ──────────────────────────
    sections = []
    current  = {"id": "node_000", "level": 0, "title": filename,
                 "text": "", "lines": [], "children": []}
    node_counter = [1]

    def make_id():
        nid = f"node_{node_counter[0]:03d}"
        node_counter[0] += 1
        return nid

    def flush(node):
        node["text"] = " ".join(node["lines"]).strip()
        node.pop("lines", None)
        sections.append(node)

    for line in lines:
        s = line.strip()
        h = re.match(r"^(#{1,3})\s+(.*)", s)
        pg = re.match(r"^\[Page (\d+)\]", s)

        if h:
            flush(current)
            lvl   = len(h.group(1))
            title = h.group(2).strip()
            current = {"id": make_id(), "level": lvl,
                       "title": title, "lines": [], "children": []}
        elif pg:
            flush(current)
            pnum = pg.group(1)
            current = {"id": make_id(), "level": 1,
                       "title": f"Page {pnum}", "lines": [], "children": []}
        else:
            if s:
                current["lines"].append(s)

    flush(current)  # save last section

    # Remove empty sections
    sections = [s for s in sections if s["text"] or s["title"] != filename]

    # ── Generate summaries via Groq ───────────────────────────
    # Batch sections to keep API calls low
    BATCH = 12
    for i in range(0, len(sections), BATCH):
        batch = sections[i : i + BATCH]
        batch_text = ""
        for sec in batch:
            preview = sec["text"][:400] if sec["text"] else "(no body text)"
            batch_text += f'\n\nSection ID: {sec["id"]}\nTitle: {sec["title"]}\nText preview: {preview}'

        prompt = f"""You are building a table-of-contents index for a document.
For each section below, write ONE short sentence (max 15 words) summarising what that section contains.
Return ONLY valid JSON: a list of objects with "id" and "summary" keys. No markdown, no extra text.

Sections:{batch_text}"""

        try:
            resp = client.chat.completions.create(
                model="meta-llama/llama-4-scout-17b-16e-instruct",
                messages=[{"role": "user", "content": prompt}],
                max_tokens=600,
                temperature=0.1,
            )
            raw_json = resp.choices[0].message.content.strip()
            raw_json = re.sub(r"```json|```", "", raw_json).strip()
            summaries = json.loads(raw_json)
            for item in summaries:
                for sec in sections:
                    if sec["id"] == item.get("id"):
                        sec["summary"] = item.get("summary", "")
        except Exception:
            for sec in batch:
                if "summary" not in sec:
                    sec["summary"] = sec["text"][:80] + "..." if sec["text"] else ""

    # ── Build nested tree ─────────────────────────────────────
    nested, stack = [], []
    for sec in sections:
        node = {**sec, "children": []}
        while stack and stack[-1]["level"] >= node["level"]:
            stack.pop()
        (stack[-1]["children"] if stack else nested).append(node)
        stack.append(node)

    return {
        "filename":    filename,
        "sections":    sections,         # flat list (for lookup by id)
        "tree":        nested,           # nested structure
        "total_nodes": len(sections),
        "total_words": len(text.split()),
    }


def get_section_by_id(tree_data: dict, node_id: str) -> dict | None:
    for s in tree_data["sections"]:
        if s["id"] == node_id:
            return s
    return None


# ─────────────────────────────────────────────────────────────
# STEP 2 — LLM TREE SEARCH
# Send ONLY titles + summaries to LLM → returns relevant node_ids
# ─────────────────────────────────────────────────────────────
def tree_search(question: str, tree_data: dict, client: Groq) -> dict:
    """
    Present the tree structure (titles + summaries, NOT full text) to the LLM.
    LLM reasons about which nodes are relevant and returns their IDs.
    This is the core PageIndex step — reasoning over structure, not content.
    """
    # Build compact tree representation for the LLM
    tree_repr = ""
    for sec in tree_data["sections"]:
        indent = "  " * sec["level"]
        summary = sec.get("summary", "")
        tree_repr += f"{indent}[{sec['id']}] {sec['title']}\n"
        if summary:
            tree_repr += f"{indent}    → {summary}\n"

    prompt = f"""You are navigating a document index tree to find which sections contain the answer to a question.

Below is the document's index tree. Each node has an ID, title, and summary.
Your job: reason about which nodes are most likely to contain the answer.

Question: {question}

Document Index Tree:
{tree_repr}

Think step by step about where the answer would be found in this document.
Return ONLY valid JSON — no markdown fences, no extra text:
{{
  "thinking": "<your reasoning about which sections to look at and why>",
  "node_ids": ["node_001", "node_002"]
}}

Rules:
- Select 1 to 4 most relevant node_ids
- Prefer specific subsections over general ones
- If unsure, include the parent section too
- node_ids must exactly match IDs from the tree above"""

    resp = client.chat.completions.create(
        model="meta-llama/llama-4-scout-17b-16e-instruct",
        messages=[{"role": "user", "content": prompt}],
        max_tokens=600,
        temperature=0.1,
    )

    raw = resp.choices[0].message.content.strip()
    raw = re.sub(r"```json|```", "", raw).strip()

    try:
        result = json.loads(raw)
        return {
            "thinking":  result.get("thinking", ""),
            "node_ids":  result.get("node_ids", []),
        }
    except Exception:
        # Fallback: extract node IDs from raw text
        ids = re.findall(r"node_\d+", raw)
        return {"thinking": raw, "node_ids": ids[:4]}


# ─────────────────────────────────────────────────────────────
# STEP 3 — FETCH NODES + GENERATE ANSWER
# Retrieve full text of selected nodes → LLM writes final answer
# ─────────────────────────────────────────────────────────────
def generate_answer(question: str, node_ids: list,
                    tree_data: dict, client: Groq) -> dict:
    """
    Fetch the FULL TEXT of the nodes the LLM selected in Step 2.
    Pass only that text (not the whole document) to generate the answer.
    """
    fetched = []
    for nid in node_ids:
        sec = get_section_by_id(tree_data, nid)
        if sec and sec.get("text"):
            fetched.append({
                "id":      sec["id"],
                "title":   sec["title"],
                "content": sec["text"],
            })

    if not fetched:
        return {
            "answer":   "The selected sections contained no text. Try rephrasing your question.",
            "sections": [],
        }

    context = ""
    for f in fetched:
        context += f"\n\n[Section: {f['title']} | ID: {f['id']}]\n{f['content']}"

    prompt = f"""You are a precise document assistant. Answer the question using ONLY the provided document sections.

Question: {question}

Document sections:
{context}

Instructions:
- Answer directly and completely using only the provided text
- Quote the document when useful
- If the answer is not in these sections, say: "This information was not found in the selected sections."
- At the end, mention which section(s) you used"""

    resp = client.chat.completions.create(
        model="meta-llama/llama-4-scout-17b-16e-instruct",
        messages=[{"role": "user", "content": prompt}],
        max_tokens=1200,
        temperature=0.2,
    )

    return {
        "answer":   resp.choices[0].message.content.strip(),
        "sections": fetched,
    }


# ─────────────────────────────────────────────────────────────
# TREE RENDERER
# ─────────────────────────────────────────────────────────────
def render_node(node: dict, selected_ids: set = None):
    lvl = node.get("level", 0)
    css = {0: "node-h1", 1: "node-h1", 2: "node-h2", 3: "node-h3"}.get(lvl, "node-h3")
    selected_ids = selected_ids or set()
    extra = " node-selected" if node["id"] in selected_ids else ""
    words = len(node.get("text", "").split())
    summary = node.get("summary", "")

    st.markdown(
        f"<div class='{css}{extra}'>"
        f"<span class='node-id'>{node['id']} · {words}w</span>"
        f"{node['title']}"
        + (f"<div class='node-summary'>{summary}</div>" if summary else "")
        + "</div>",
        unsafe_allow_html=True
    )
    for child in node.get("children", []):
        render_node(child, selected_ids)


# ─────────────────────────────────────────────────────────────
# SIDEBAR
# ─────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("### 📑 PageIndex Q&A")
    st.markdown("<small style='color:#64748b;'>LLM reasons over tree · No vectors · No RAG</small>",
                unsafe_allow_html=True)
    st.divider()

    groq_key = st.text_input("Groq API Key", type="password",
                              placeholder="gsk_...", help="Free key at console.groq.com")

    st.divider()
    st.markdown("**📁 Upload Document**")
    st.markdown("<small style='color:#64748b;'>PDF or plain text (TXT · MD · DOCX)</small>",
                unsafe_allow_html=True)

    uploaded = st.file_uploader("doc", type=["pdf","txt","md","docx"],
                                 label_visibility="collapsed")

    if uploaded and groq_key:
        if st.button("⚙️ Build Page Index Tree", type="primary", use_container_width=True):
            with st.spinner("Extracting text…"):
                text = extract_text(uploaded)
            if not text.strip():
                st.error("Could not extract text from file.")
            else:
                client = Groq(api_key=groq_key)
                with st.spinner("Building tree index and generating section summaries…"):
                    tree = build_tree(text, uploaded.name, client)
                st.session_state.tree     = tree
                st.session_state.filename = uploaded.name
                st.session_state.doc_id   = hashlib.md5(uploaded.name.encode()).hexdigest()[:6]
                st.session_state.history  = []
                st.success(f"✅ {tree['total_nodes']} sections indexed")

    elif uploaded and not groq_key:
        st.warning("Enter your Groq API key first.")

    # Doc info
    if st.session_state.tree:
        tree = st.session_state.tree
        st.divider()
        st.markdown("**📄 Indexed Document**")
        st.markdown(
            f"<div style='font-size:13px;font-weight:500;color:#1e1e2e;'>{tree['filename']}</div>"
            f"<div style='font-size:11px;color:#64748b;'>"
            f"{tree['total_nodes']} sections · {tree['total_words']:,} words</div>",
            unsafe_allow_html=True
        )
        if st.button("🗑️ Clear Document", use_container_width=True):
            st.session_state.tree     = None
            st.session_state.filename = None
            st.session_state.history  = []
            st.rerun()

    # How it works
    st.divider()
    st.markdown("**How PageIndex works**")
    for step, desc in [
        ("1", "Parse document → section tree with summaries"),
        ("2", "LLM reads tree titles/summaries → selects relevant nodes"),
        ("3", "Fetch full text of chosen nodes → LLM answers"),
    ]:
        st.markdown(
            f"<div class='step-row'>"
            f"<span class='step-badge'>{step}</span>{desc}</div>",
            unsafe_allow_html=True
        )


# ─────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────
st.markdown("## 📑 PageIndex Q&A")
st.markdown(
    "<p style='color:#64748b;margin-top:-8px;'>"
    "LLM reasons over your document's index tree to find answers — "
    "no vectors, no chunking, no embeddings.</p>",
    unsafe_allow_html=True
)

if not st.session_state.tree:
    st.markdown("""
    <div style='text-align:center;padding:80px 20px;'>
        <div style='font-size:64px;'>📑</div>
        <div style='font-size:22px;font-weight:700;color:#1e1e2e;margin:16px 0 10px;'>
            Upload a document to begin</div>
        <div style='color:#64748b;font-size:15px;line-height:1.7;'>
            Upload a PDF or text file in the sidebar<br>
            and click <b>Build Page Index Tree</b>
        </div>
        <div style='margin-top:32px;background:#f0f9ff;border:1px solid #bae6fd;
                    border-radius:12px;padding:20px;max-width:480px;margin-inline:auto;
                    font-size:13px;color:#0c4a6e;text-align:left;'>
            <b>PageIndex vs RAG:</b><br><br>
            Traditional RAG splits documents into chunks and searches by vector similarity.<br><br>
            PageIndex builds a <b>tree index</b> and asks the LLM to <b>reason</b>
            about which section would contain the answer — like a human reading a table of contents.
        </div>
    </div>""", unsafe_allow_html=True)
    st.stop()

# ── Tabs ──────────────────────────────────────────────────────
tab_qa, tab_tree = st.tabs(["💬 Ask Questions", "🌲 Index Tree"])


# ─────────────────────────────────────────────────────────────
# TAB 1 — Q&A
# ─────────────────────────────────────────────────────────────
with tab_qa:

    # Collect all selected node IDs from history for tree highlighting
    all_selected = set()
    for msg in st.session_state.history:
        for nid in msg.get("node_ids", []):
            all_selected.add(nid)

    # ── Display history ───────────────────────────────────────
    for msg in st.session_state.history:
        if msg["role"] == "user":
            st.markdown(f"<div class='bubble-user'>🙋 {msg['content']}</div>",
                        unsafe_allow_html=True)
        else:
            # Step 2 thinking
            if msg.get("thinking"):
                with st.expander("🔍 LLM tree search reasoning", expanded=False):
                    st.markdown(
                        f"<div class='bubble-thinking'>{msg['thinking']}</div>",
                        unsafe_allow_html=True
                    )
            # Selected nodes
            if msg.get("node_ids"):
                chips = ""
                for nid in msg["node_ids"]:
                    sec = get_section_by_id(st.session_state.tree, nid)
                    title = sec["title"] if sec else nid
                    chips += f"<span class='chip-section'>§ {title}</span><span class='chip-node'>{nid}</span>"
                st.markdown(
                    f"<div style='margin:4px 0 8px;'>"
                    f"<span style='font-size:11px;color:#6b7280;'>Sections retrieved: </span>{chips}</div>",
                    unsafe_allow_html=True
                )
            # Answer
            answer_html = (msg["content"]
                           .replace("\n\n", "<br><br>")
                           .replace("\n", "<br>"))
            st.markdown(f"<div class='bubble-bot'>{answer_html}</div>",
                        unsafe_allow_html=True)

    # ── Suggestions ───────────────────────────────────────────
    if not st.session_state.history:
        st.markdown("<span class='label'>Try asking</span>", unsafe_allow_html=True)
        suggestions = [
            "What is the main topic of this document?",
            "What are the key conclusions or findings?",
            "List all the main sections covered",
            "What does the introduction say?",
        ]
        cols = st.columns(2)
        for i, q in enumerate(suggestions):
            if cols[i % 2].button(q, key=f"sug_{i}", use_container_width=True):
                st.session_state._pending = q
                st.rerun()

    # ── Process pending (from suggestion) ─────────────────────
    def run_pageindex_qa(question: str):
        client = Groq(api_key=groq_key)
        tree   = st.session_state.tree

        # Step 2 — tree search
        search_result = tree_search(question, tree, client)
        node_ids      = search_result["node_ids"]
        thinking      = search_result["thinking"]

        # Step 3 — fetch + answer
        answer_result = generate_answer(question, node_ids, tree, client)

        st.session_state.history.append({"role": "user", "content": question})
        st.session_state.history.append({
            "role":     "assistant",
            "content":  answer_result["answer"],
            "thinking": thinking,
            "node_ids": node_ids,
            "sections": answer_result["sections"],
        })

    if hasattr(st.session_state, "_pending"):
        q = st.session_state._pending
        del st.session_state._pending
        with st.spinner("Step 2: LLM searching tree… Step 3: Generating answer…"):
            run_pageindex_qa(q)
        st.rerun()

    # ── Input ─────────────────────────────────────────────────
    st.markdown("<br>", unsafe_allow_html=True)
    c1, c2 = st.columns([5, 1])
    with c1:
        question = st.text_input("q", placeholder="Ask anything about your document…",
                                  label_visibility="collapsed", key="q_box")
    with c2:
        ask = st.button("Ask →", type="primary", use_container_width=True)

    if ask and question.strip():
        if not groq_key:
            st.warning("Enter your Groq API key in the sidebar.")
        else:
            with st.spinner("Step 2: LLM searching tree… Step 3: Generating answer…"):
                run_pageindex_qa(question.strip())
            st.rerun()

    if st.session_state.history:
        if st.button("🗑️ Clear conversation", use_container_width=True):
            st.session_state.history = []
            st.rerun()


# ─────────────────────────────────────────────────────────────
# TAB 2 — Index Tree
# ─────────────────────────────────────────────────────────────
with tab_tree:
    tree = st.session_state.tree

    # Collect selected node IDs from last answer
    last_selected = set()
    for msg in reversed(st.session_state.history):
        if msg.get("node_ids"):
            last_selected = set(msg["node_ids"])
            break

    col_info, col_tree = st.columns([1, 3])

    with col_info:
        st.markdown("<span class='label'>Document stats</span>", unsafe_allow_html=True)
        for num, label in [
            (tree["total_nodes"], "Sections indexed"),
            (f"{tree['total_words']:,}", "Total words"),
            (sum(1 for s in tree["sections"] if s["level"] == 1), "H1 sections"),
            (sum(1 for s in tree["sections"] if s["level"] == 2), "H2 sections"),
            (sum(1 for s in tree["sections"] if s["level"] == 3), "H3 sections"),
        ]:
            st.markdown(
                f"<div class='stat'><div class='stat-n'>{num}</div>"
                f"<div class='stat-l'>{label}</div></div><br>",
                unsafe_allow_html=True
            )

        if last_selected:
            st.markdown("<span class='label'>Last retrieved</span>", unsafe_allow_html=True)
            for nid in last_selected:
                sec = get_section_by_id(tree, nid)
                title = sec["title"] if sec else nid
                st.markdown(
                    f"<div style='background:#f0fdf4;border:1px solid #bbf7d0;"
                    f"border-radius:8px;padding:8px 12px;margin-bottom:6px;"
                    f"font-size:12px;'>"
                    f"<b style='color:#166534;'>{nid}</b><br>"
                    f"<span style='color:#374151;'>{title}</span></div>",
                    unsafe_allow_html=True
                )

    with col_tree:
        st.markdown("<span class='label'>Page index tree</span>", unsafe_allow_html=True)
        if last_selected:
            st.markdown(
                "<small style='color:#22c55e;'>🟢 Green outline = sections retrieved for last question</small>",
                unsafe_allow_html=True
            )
        for node in tree["tree"]:
            render_node(node, last_selected)