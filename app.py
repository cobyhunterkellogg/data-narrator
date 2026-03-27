"""
Data-to-Narrative Converter
Turns CSV/Excel exports into executive-ready analyst memos with charts.
Run: python3 -m streamlit run app.py
"""

import streamlit as st
import pandas as pd
import anthropic
import os
import io
import re
import json
import tempfile
import subprocess
from datetime import datetime
from dotenv import load_dotenv
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker

load_dotenv()
client = anthropic.Anthropic(api_key=os.getenv("ANTHROPIC_API_KEY"))
MODEL = "claude-opus-4-5"

# ── Colour palette (professional / neutral) ────────────────────────────────────
COLORS = ["#2E75B6", "#C00000", "#70AD47", "#ED7D31", "#7030A0", "#00B0F0", "#FFC000"]


# ══════════════════════════════════════════════════════════════════════════════
# COLUMN DETECTION HELPERS
# ══════════════════════════════════════════════════════════════════════════════

def _find_col(df, keywords):
    """Return the first column whose name contains any of the keywords (case-insensitive)."""
    for col in df.columns:
        if any(k.lower() in col.lower() for k in keywords):
            return col
    return None


def _find_label_col(df):
    """Return best 'label' column — title > name > first text column."""
    for kw in ["title", "name", "show", "content", "program"]:
        col = _find_col(df, [kw])
        if col:
            return col
    text_cols = df.select_dtypes(include="object").columns.tolist()
    return text_cols[0] if text_cols else None


def _find_group_col(df):
    """Return best grouping/category column."""
    for kw in ["type", "genre", "category", "content_type", "platform", "windowing"]:
        col = _find_col(df, [kw])
        if col:
            return col
    return None


# ══════════════════════════════════════════════════════════════════════════════
# CHART GENERATION
# ══════════════════════════════════════════════════════════════════════════════

def _style_ax(ax, title):
    ax.set_title(title, fontsize=12, fontweight="bold", pad=10)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.tick_params(labelsize=9)


def generate_charts(df):
    """
    Intelligently detect columns and produce up to 3 relevant charts.
    Returns a list of (title, BytesIO) tuples.
    """
    charts = []

    rev_col = _find_col(df, ["revenue", "rev", "income", "earnings", "sales"])
    watch_col = _find_col(df, ["watch_time", "watch time", "duration", "minutes", "avg_watch"])
    viewer_col = _find_col(df, ["unique_viewer", "viewers", "unique_stream", "audience"])
    stream_col = _find_col(df, ["stream", "plays", "views", "impressions"])
    label_col = _find_label_col(df)
    group_col = _find_group_col(df)

    # ── Chart 1: Revenue by Title (bar) ───────────────────────────────────────
    if rev_col and label_col:
        agg = df.groupby(label_col)[rev_col].sum().sort_values(ascending=True)
        # Only show titles with revenue > 0
        agg = agg[agg > 0]
        if not agg.empty:
            fig, ax = plt.subplots(figsize=(8, max(3, len(agg) * 0.45)))
            bars = ax.barh(agg.index, agg.values, color=COLORS[0], edgecolor="white")
            ax.xaxis.set_major_formatter(
                mticker.FuncFormatter(lambda x, _: f"${x/1000:.0f}K" if x < 1_000_000 else f"${x/1_000_000:.1f}M")
            )
            _style_ax(ax, f"Total Revenue by Title")
            ax.set_xlabel("Total Revenue (USD)")
            plt.tight_layout()
            buf = io.BytesIO()
            fig.savefig(buf, format="png", dpi=150, bbox_inches="tight")
            buf.seek(0)
            charts.append(("Total Revenue by Title", fig, buf))
            plt.close(fig)

    # ── Chart 2: Watch Time vs Revenue scatter (coloured by group) ────────────
    if rev_col and watch_col and label_col:
        plot_df = df[[label_col, watch_col, rev_col]].copy()
        if group_col:
            plot_df[group_col] = df[group_col]
        plot_df = plot_df.dropna()
        plot_df = plot_df[plot_df[rev_col] > 0]

        if len(plot_df) >= 3:
            fig, ax = plt.subplots(figsize=(8, 5))
            if group_col and group_col in plot_df.columns:
                groups = plot_df[group_col].unique()
                for i, g in enumerate(groups):
                    sub = plot_df[plot_df[group_col] == g]
                    ax.scatter(sub[watch_col], sub[rev_col],
                               label=g, color=COLORS[i % len(COLORS)], s=80, alpha=0.85)
                ax.legend(fontsize=8, title=group_col.replace("_", " ").title())
            else:
                ax.scatter(plot_df[watch_col], plot_df[rev_col], color=COLORS[0], s=80, alpha=0.85)

            # Label each point
            for _, row in plot_df.iterrows():
                ax.annotate(
                    str(row[label_col])[:18],
                    (row[watch_col], row[rev_col]),
                    textcoords="offset points", xytext=(5, 3), fontsize=7, color="#444"
                )

            ax.yaxis.set_major_formatter(
                mticker.FuncFormatter(lambda x, _: f"${x/1000:.0f}K")
            )
            ax.set_xlabel(watch_col.replace("_", " ").title() + " (minutes)", fontsize=10)
            ax.set_ylabel("Revenue (USD)", fontsize=10)
            _style_ax(ax, "Watch Time vs. Revenue")
            plt.tight_layout()
            buf = io.BytesIO()
            fig.savefig(buf, format="png", dpi=150, bbox_inches="tight")
            buf.seek(0)
            charts.append(("Watch Time vs. Revenue", fig, buf))
            plt.close(fig)

    # ── Chart 3: Revenue per Unique Viewer by group (bar) ─────────────────────
    if rev_col and viewer_col and group_col:
        grp = df[df[rev_col] > 0].groupby(group_col).agg(
            total_rev=(rev_col, "sum"),
            total_viewers=(viewer_col, "sum")
        )
        grp = grp[grp["total_viewers"] > 0]
        grp["rev_per_viewer"] = grp["total_rev"] / grp["total_viewers"]
        grp = grp.sort_values("rev_per_viewer", ascending=False)

        if not grp.empty:
            fig, ax = plt.subplots(figsize=(7, 4))
            bar_colors = COLORS[:len(grp)]
            ax.bar(grp.index, grp["rev_per_viewer"], color=bar_colors, edgecolor="white", width=0.55)
            ax.yaxis.set_major_formatter(
                mticker.FuncFormatter(lambda x, _: f"${x:.3f}")
            )
            _style_ax(ax, "Revenue per Unique Viewer by Content Type")
            ax.set_ylabel("Revenue / Viewer (USD)", fontsize=10)
            ax.tick_params(axis="x", labelsize=9)
            plt.tight_layout()
            buf = io.BytesIO()
            fig.savefig(buf, format="png", dpi=150, bbox_inches="tight")
            buf.seek(0)
            charts.append(("Revenue per Unique Viewer", fig, buf))
            plt.close(fig)

    # ── Fallback: top numeric columns bar chart ────────────────────────────────
    if not charts:
        num_cols = df.select_dtypes(include="number").columns.tolist()
        if num_cols and label_col:
            col = num_cols[0]
            agg = df.groupby(label_col)[col].sum().sort_values(ascending=False).head(10)
            fig, ax = plt.subplots(figsize=(8, 4))
            ax.bar(agg.index, agg.values, color=COLORS[0], edgecolor="white")
            plt.xticks(rotation=35, ha="right", fontsize=8)
            _style_ax(ax, f"{col.replace('_', ' ').title()} by {label_col.replace('_', ' ').title()}")
            plt.tight_layout()
            buf = io.BytesIO()
            fig.savefig(buf, format="png", dpi=150, bbox_inches="tight")
            buf.seek(0)
            charts.append((col, fig, buf))
            plt.close(fig)

    return charts


# ══════════════════════════════════════════════════════════════════════════════
# WORD DOC EXPORT
# ══════════════════════════════════════════════════════════════════════════════

def _find_node():
    """Find the Node.js executable using a login shell (same PATH as Terminal)."""
    import shutil, glob

    # 1. Ask a login shell — this honours .zshrc / .bash_profile / nvm / homebrew
    for shell in ["/bin/zsh", "/bin/bash"]:
        if os.path.exists(shell):
            try:
                result = subprocess.run(
                    [shell, "-l", "-c", "which node"],
                    capture_output=True, text=True, timeout=5
                )
                path = result.stdout.strip()
                if path and os.path.exists(path):
                    return path
            except Exception:
                pass

    # 2. shutil.which against current PATH
    node = shutil.which("node")
    if node:
        return node

    # 3. Hardcoded common macOS install locations
    candidates = [
        "/usr/local/bin/node",
        "/opt/homebrew/bin/node",
        "/opt/local/bin/node",
        "/usr/bin/node",
        os.path.expanduser("~/.nvm/versions/node/*/bin/node"),
    ]
    for path in candidates:
        matches = glob.glob(path)
        if matches:
            return matches[0]
        if os.path.exists(path):
            return path

    return None


def export_docx(memo_text, charts, context, question):
    """
    Generate a Roku-branded .docx memo with embedded charts using docx-js (Node.js).
    Falls back to a simple python-docx version if Node.js is unavailable.
    Returns a BytesIO of the Word document.
    """
    # ── Find the Node.js script relative to this file ─────────────────────────
    script_dir = os.path.dirname(os.path.abspath(__file__))
    js_script  = os.path.join(script_dir, "scripts", "make_docx.js")
    node_modules = os.path.join(script_dir, "node_modules")
    node_exe = _find_node()

    use_node = (
        node_exe is not None
        and os.path.exists(js_script)
        and os.path.exists(node_modules)
    )

    if use_node:
        with tempfile.TemporaryDirectory() as tmpdir:
            # Save each chart as a PNG temp file
            chart_paths = []
            for chart_title, _fig, buf in charts:
                img_path = os.path.join(tmpdir, f"chart_{len(chart_paths)}.png")
                buf.seek(0)
                with open(img_path, "wb") as f:
                    f.write(buf.read())
                chart_paths.append({"title": chart_title, "path": img_path})

            output_path = os.path.join(tmpdir, "memo.docx")

            config = {
                "memo_text":     memo_text,
                "chart_paths":   chart_paths,
                "output_path":   output_path,
                "generated_date": datetime.now().strftime("%B %d, %Y"),
            }
            config_path = os.path.join(tmpdir, "config.json")
            with open(config_path, "w") as f:
                json.dump(config, f)

            result = subprocess.run(
                [node_exe, js_script, config_path],
                capture_output=True,
                text=True,
                cwd=script_dir,
            )

            if result.returncode == 0 and os.path.exists(output_path):
                with open(output_path, "rb") as f:
                    out = io.BytesIO(f.read())
                out.seek(0)
                return out

    # ── Fallback: basic python-docx ───────────────────────────────────────────
    from docx import Document
    from docx.shared import Inches, Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement

    doc = Document()
    for section in doc.sections:
        section.top_margin    = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin   = Inches(1.25)
        section.right_margin  = Inches(1.25)

    p = doc.add_paragraph()
    run = p.add_run("EXECUTIVE MEMORANDUM")
    run.bold = True
    run.font.size = Pt(16)
    run.font.color.rgb = RGBColor(0x6C, 0x1B, 0xCA)
    doc.add_paragraph(f"Generated: {datetime.now().strftime('%B %d, %Y')}")
    doc.add_paragraph("")

    def _add_runs(para, text):
        """Add runs to a paragraph, converting **bold** markdown to bold runs."""
        for part in re.split(r"(\*\*[^*]+\*\*)", text):
            if part.startswith("**") and part.endswith("**"):
                para.add_run(part[2:-2]).bold = True
            elif part:
                para.add_run(part)

    for line in memo_text.split("\n"):
        s = line.strip()
        if not s or s == "---":
            doc.add_paragraph("")
            continue
        # Strip markdown bold markers before header detection
        plain = re.sub(r"\*\*([^*]+)\*\*", r"\1", s).strip("*").strip()
        letters = re.sub(r"[^A-Za-z]", "", plain)
        if letters and letters == letters.upper() and len(letters) >= 3 and not plain.startswith("-") and not re.match(r"^\d+\.", plain):
            p = doc.add_paragraph()
            r = p.add_run(plain)
            r.bold = True
            r.font.color.rgb = RGBColor(0x6C, 0x1B, 0xCA)
            r.font.size = Pt(11)
        elif s.startswith("- "):
            p = doc.add_paragraph(style="List Bullet")
            _add_runs(p, s[2:])
        elif re.match(r"^\d+\.\s", s):
            p = doc.add_paragraph(style="List Number")
            _add_runs(p, re.sub(r"^\d+\.\s", "", s))
        else:
            p = doc.add_paragraph()
            _add_runs(p, s)

    if charts:
        doc.add_page_break()
        doc.add_paragraph("DATA VISUALIZATIONS").runs[0].bold = True
        for chart_title, _fig, buf in charts:
            doc.add_paragraph(chart_title)
            buf.seek(0)
            doc.add_picture(buf, width=Inches(5.5))
            doc.add_paragraph("")

    out = io.BytesIO()
    doc.save(out)
    out.seek(0)
    return out


# ══════════════════════════════════════════════════════════════════════════════
# MEMO GENERATION
# ══════════════════════════════════════════════════════════════════════════════

def _generate_memo(df, context, question, audience, length):
    """Sends data summary + context to Claude and returns a formatted memo."""

    summary_parts = []
    summary_parts.append(f"Columns: {', '.join(df.columns.tolist())}")
    summary_parts.append(f"Row count: {len(df)}")

    numeric_df = df.select_dtypes(include="number")
    if not numeric_df.empty:
        stats = numeric_df.describe().round(1).to_string()
        summary_parts.append(f"\nNumeric column statistics:\n{stats}")

    cat_cols = df.select_dtypes(include="object").columns.tolist()
    for col in cat_cols[:6]:
        top = df[col].value_counts().head(5)
        summary_parts.append(f"\nTop values in '{col}':\n{top.to_string()}")

    sample = df.head(40).to_csv(index=False)
    summary_parts.append(f"\nData sample (first 40 rows):\n{sample}")

    data_summary = "\n".join(summary_parts)

    length_guide = {
        "Concise (1 page)":    "Write a concise memo of approximately 350-450 words.",
        "Standard (2 pages)":  "Write a standard memo of approximately 700-900 words.",
        "Detailed (3+ pages)": "Write a detailed memo of approximately 1200-1500 words.",
    }
    audience_guide = {
        "VP / Director level":      "The reader is a VP or Director. Be direct, lead with findings, and include specific numbers. Skip methodology.",
        "C-Suite / Executive team": "The reader is a C-suite executive. Lead with the single most important insight and recommendation. Be extremely concise and confident.",
        "Peer analyst / Manager":   "The reader is a peer analyst or manager. You can include more analytical detail and methodology notes.",
        "External partner":         "The reader is an external partner. Provide context for any internal terminology and focus on the business implications.",
    }

    PROMPT = f"""
You are a senior strategy analyst at a major streaming company. You have been given a data export and asked to produce an executive-ready memo.

BUSINESS CONTEXT:
{context}

BUSINESS QUESTION TO ANSWER:
{question}

AUDIENCE GUIDANCE:
{audience_guide[audience]}

LENGTH GUIDANCE:
{length_guide[length]}

DATA SUMMARY:
{data_summary}

Write a professional analyst memo that:
1. Opens with a clear SUBJECT line and DATE
2. Leads with a 2-3 sentence EXECUTIVE SUMMARY stating the single most important finding
3. Covers KEY FINDINGS section with 3-5 specific, data-backed observations — use actual numbers from the data
4. Identifies TRENDS AND PATTERNS — what is growing, declining, or surprising
5. Highlights RISKS OR WATCH AREAS — anything that warrants monitoring
6. Closes with RECOMMENDATIONS — 2-3 specific, actionable next steps tied directly to the findings
7. Ends with a BOTTOM LINE — one sentence that captures the single most important takeaway

Write in a professional but direct tone. Every claim must be grounded in the data provided.
Do not use phrases like "based on the data" repeatedly — state findings confidently.
Format section headers in ALL CAPS. Use **bold** for key terms and numbers.
"""

    response = client.messages.create(
        model=MODEL,
        max_tokens=2000,
        messages=[{"role": "user", "content": PROMPT}]
    )
    return response.content[0].text.strip()


# ══════════════════════════════════════════════════════════════════════════════
# PAGE CONFIG & STYLES
# ══════════════════════════════════════════════════════════════════════════════

st.set_page_config(
    page_title="Data to Narrative",
    page_icon="📝",
    layout="wide",
)

st.markdown("""
<style>
    .main-title  { font-size: 2.2rem; font-weight: 700; color: #1F4E79; }
    .sub-title   { font-size: 1.05rem; color: #666; margin-bottom: 1.5rem; }
    .section     { font-size: 1.2rem; font-weight: 600; color: #2E75B6; margin-top: 1.2rem; }
    .memo-box    { background: #FAFCFF; border: 1px solid #C8D8EA; border-radius: 6px;
                   padding: 1.5rem 2rem; font-family: Georgia, serif; line-height: 1.7;
                   font-size: 0.97rem; white-space: pre-wrap; }
</style>
""", unsafe_allow_html=True)

st.markdown('<p class="main-title">📝 Data to Narrative</p>', unsafe_allow_html=True)
st.markdown(
    '<p class="sub-title">Upload a CSV or Excel export — get back an executive memo with supporting charts.</p>',
    unsafe_allow_html=True,
)
st.divider()

# ══════════════════════════════════════════════════════════════════════════════
# SIDEBAR
# ══════════════════════════════════════════════════════════════════════════════

with st.sidebar:
    st.markdown("### Context")
    st.caption("Help Claude understand what this data is about so the memo is relevant and specific.")

    business_context = st.text_area(
        "What is this data about?",
        placeholder="e.g. Weekly viewership and engagement metrics for The Roku Channel AVOD content, Q1 2024",
        height=100,
    )

    business_question = st.text_area(
        "What business question are you trying to answer?",
        placeholder="e.g. Which content genres are driving the most engagement on AVOD, and where should we invest next?",
        height=100,
    )

    audience = st.selectbox(
        "Who is the memo for?",
        ["VP / Director level", "C-Suite / Executive team", "Peer analyst / Manager", "External partner"],
    )

    memo_length = st.selectbox(
        "Memo length",
        ["Concise (1 page)", "Standard (2 pages)", "Detailed (3+ pages)"],
    )

# ══════════════════════════════════════════════════════════════════════════════
# FILE UPLOAD
# ══════════════════════════════════════════════════════════════════════════════

col1, col2 = st.columns([3, 1])

with col1:
    uploaded_file = st.file_uploader(
        "Upload your data file",
        type=["csv", "xlsx", "xls"],
        help="Export your data from Tableau, Looker, or Excel as a CSV or XLSX file",
    )

with col2:
    st.markdown("<br>", unsafe_allow_html=True)
    use_sample = st.button("📂 Use sample data", use_container_width=True)

if use_sample:
    sample_path = "sample_data/streaming_viewership_sample.csv"
    if os.path.exists(sample_path):
        df = pd.read_csv(sample_path)
        st.session_state["df"] = df
        st.session_state["filename"] = "streaming_viewership_sample.csv"
        if not business_context:
            st.info("💡 Tip: Add context in the sidebar to get a more specific memo.")

if uploaded_file:
    if uploaded_file.name.endswith(".csv"):
        df = pd.read_csv(uploaded_file)
    else:
        df = pd.read_excel(uploaded_file)
    st.session_state["df"] = df
    st.session_state["filename"] = uploaded_file.name

# ══════════════════════════════════════════════════════════════════════════════
# DATA PREVIEW
# ══════════════════════════════════════════════════════════════════════════════

if "df" in st.session_state:
    df = st.session_state["df"]

    st.markdown('<p class="section">📊 Data Preview</p>', unsafe_allow_html=True)
    st.caption(f"{st.session_state['filename']} · {len(df)} rows · {len(df.columns)} columns")

    with st.expander("View data", expanded=False):
        st.dataframe(df, use_container_width=True)

    c1, c2, c3 = st.columns(3)
    c1.metric("Rows", f"{len(df):,}")
    c2.metric("Columns", len(df.columns))
    numeric_cols = df.select_dtypes(include="number").columns.tolist()
    c3.metric("Numeric columns", len(numeric_cols))

    st.divider()

    # ── Generate button ────────────────────────────────────────────────────────
    ready = business_context.strip() and business_question.strip()
    if not ready:
        st.info("👈 Add context and a business question in the sidebar to generate your memo.")
    else:
        if st.button("✍️ Generate Memo + Charts", type="primary"):
            with st.spinner("Analyzing data and writing memo..."):
                memo = _generate_memo(df, business_context, business_question, audience, memo_length)
            st.session_state["memo"] = memo

            with st.spinner("Building charts..."):
                charts = generate_charts(df)
            st.session_state["charts"] = charts

# ══════════════════════════════════════════════════════════════════════════════
# RESULTS: MEMO + CHARTS + EXPORT
# ══════════════════════════════════════════════════════════════════════════════

if "memo" in st.session_state and st.session_state["memo"]:
    memo = st.session_state["memo"]
    charts = st.session_state.get("charts", [])

    # ── Memo display ──────────────────────────────────────────────────────────
    st.markdown('<p class="section">📄 Executive Memo</p>', unsafe_allow_html=True)
    st.markdown(memo)

    # ── Charts display ────────────────────────────────────────────────────────
    if charts:
        st.divider()
        st.markdown('<p class="section">📈 Supporting Charts</p>', unsafe_allow_html=True)

        if len(charts) == 1:
            chart_title, fig, _ = charts[0]
            st.subheader(chart_title)
            st.pyplot(fig, use_container_width=True)
        elif len(charts) == 2:
            cols = st.columns(2)
            for i, (chart_title, fig, _) in enumerate(charts):
                with cols[i]:
                    st.subheader(chart_title)
                    st.pyplot(fig, use_container_width=True)
        else:
            # First chart full width, rest in columns
            chart_title, fig, _ = charts[0]
            st.subheader(chart_title)
            st.pyplot(fig, use_container_width=True)
            cols = st.columns(2)
            for i, (chart_title, fig, _) in enumerate(charts[1:]):
                with cols[i % 2]:
                    st.subheader(chart_title)
                    st.pyplot(fig, use_container_width=True)

    # ── Export buttons ────────────────────────────────────────────────────────
    st.divider()
    st.markdown("### 📥 Export")

    dl1, dl2, dl3, _ = st.columns([1.2, 1.2, 1, 1])

    timestamp = datetime.now().strftime("%Y%m%d_%H%M")

    with dl1:
        # Word doc with charts embedded
        docx_buf = export_docx(
            memo, charts,
            business_context, business_question
        )
        st.download_button(
            "📝 Download as Word Doc",
            data=docx_buf,
            file_name=f"memo_{timestamp}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
        )

    with dl2:
        st.download_button(
            "📄 Download as Text (.txt)",
            data=memo.encode(),
            file_name=f"memo_{timestamp}.txt",
            mime="text/plain",
            use_container_width=True,
        )

    with dl3:
        if st.button("🔄 Regenerate", use_container_width=True):
            for key in ["memo", "charts"]:
                if key in st.session_state:
                    del st.session_state[key]
            st.rerun()
