import streamlit as st
import requests
import time
import io
import re
from google import genai
from docx import Document

st.set_page_config(page_title="ResearchBot Pro", layout="wide", page_icon="🎓")
st.title("🎓 ResearchBot Pro Edition")
st.caption("Generate peer-reviewed academic papers with REAL, recent citations.")

st.sidebar.header("⚙️ Settings")
api_key = st.sidebar.text_input("Enter your Google AI API Key", type="password")
st.sidebar.info("Get your free key at: aistudio.google.com/app/apikey")

def get_real_references(topic, min_year=2020, count=15):
    url = "https://api.crossref.org/works"
    params = {
        "query.bibliographic": topic,
        "rows": count,
        "filter": f"from-pub-date:{min_year}-01-01,type:journal-article",
        "sort": "relevance", "order": "desc"
    }
    headers = {"User-Agent": "ResearchBot/1.0 (mailto:you@example.com)"}
    try:
        r = requests.get(url, params=params, headers=headers, timeout=30)
        r.raise_for_status()
        items = r.json()["message"]["items"]
        refs = []
        for it in items:
            authors = it.get("author", [])
            parts = []
            for a in authors:
                fam = a.get("family", ""); giv = a.get("given", "")
                ini = "".join(p[0]+"." for p in giv.split() if p)
                if fam and ini: parts.append(f"{fam}, {ini}")
                elif fam: parts.append(fam)
            if len(parts) > 1: author_str = ", ".join(parts[:-1]) + ", & " + parts[-1]
            elif parts: author_str = parts[0]
            else: continue
            year = ""
            dp = it.get("issued", {}).get("date-parts", [])
            if dp and dp[0]: year = str(dp[0][0])
            title = (it.get("title") or [""])[0]
            journal = (it.get("container-title") or [""])[0]
            ref = f"{author_str} ({year}). {title}. {journal}"
            if it.get("volume"): ref += f", {it['volume']}"
            if it.get("issue"): ref += f"({it['issue']})"
            if it.get("page"): ref += f", {it['page']}"
            if it.get("DOI"): ref += f". https://doi.org/{it['DOI']}"
            refs.append(ref)
        citation_bank = "\n".join(f"- {r}" for r in refs)
        return refs, citation_bank
    except Exception:
        return [], "Error fetching references."

def add_markdown_table_to_doc(doc, table_lines):
    data = []
    for line in table_lines:
        if re.match(r'^\s*\|[\s\-:]+\|', line): continue
        cells = [c.strip() for c in line.strip('|').split('|')]
        if cells: data.append(cells)
    if not data: return
    rows, cols = len(data), len(data[0])
    table = doc.add_table(rows=rows, cols=cols)
    table.style = 'Table Grid'
    for i, row_data in enumerate(data):
        for j, cell_text in enumerate(row_data):
            if j < cols:
                table.cell(i, j).text = cell_text
                if i == 0:
                    for p in table.cell(i, j).paragraphs:
                        for run in p.runs: run.bold = True

def write_section_to_doc(doc, text):
    lines = text.split('\n')
    buf = []
    for line in lines:
        # 1. Check for Table
        if line.strip().startswith('|') and line.strip().endswith('|'):
            buf.append(line)
        else:
            # If we were building a table, finish it
            if buf: 
                add_markdown_table_to_doc(doc, buf)
                buf = []
            
            # 2. Check for Headings (The Fix!)
            if line.startswith('# '):
                doc.add_heading(line.replace('# ', ''), level=1)
            elif line.startswith('## '):
                doc.add_heading(line.replace('## ', ''), level=2)
            elif line.startswith('### '):
                doc.add_heading(line.replace('### ', ''), level=3)
            else:
                # Normal text
                if line.strip():
                    doc.add_paragraph(line)
    
    # Catch any table at the very end
    if buf: 
        add_markdown_table_to_doc(doc, buf)

def generate_section(client, prompt):
    for _ in range(3):
        try:
            return client.models.generate_content(model='gemini-3.5-flash-lite', contents=prompt).text
        except Exception as e:
            if "503" in str(e) or "UNAVAILABLE" in str(e): time.sleep(10)
            else: return f"Error: {e}"
    return "Failed after retries."

with st.form("research_form"):
    st.subheader("1. Define Your Research")
    c1, c2 = st.columns(2)
    with c1:
        topic = st.text_input("Research Topic", "The impact of daily coffee consumption on workplace productivity")
        journal = st.text_input("Target Journal Style", "Istanbul Management Journal")
    with c2:
        word_count = st.text_input("Target Word Count", "6000")
        rtype = st.selectbox("Research Type", ["Secondary (Existing Data)", "Primary (New Survey)"])
    submitted = st.form_submit_button("🚀 Generate Academic Paper", type="primary")

if submitted:
    if not api_key:
        st.error("⚠️ Enter your API key in the sidebar first.")
    else:
        st.success("Starting engine...")
        bar = st.progress(0); status = st.empty()
        status.text("🔍 Fetching real citations from CrossRef...")
        real_refs, citation_bank = get_real_references(topic)
        bar.progress(10)
        client = genai.Client(api_key=api_key)
        prompts = {
            "1. ABSTRACT & INTRODUCTION": f"Senior professor. Topic: {topic}. Journal: {journal}. ONLY cite these REAL papers:\n{citation_bank}\nWrite Structured Abstract (Purpose, Design, Findings, Originality) + Introduction (800 words, RQs, theory, contributions).",
            "2. LITERATURE REVIEW": f"Senior professor. Topic: {topic}. Journal: {journal}. ONLY cite these REAL papers:\n{citation_bank}\nWrite Literature Review (1500 words) with subheadings 2.1, 2.2, 2.3.",
            "3. METHODOLOGY": f"Senior professor. Topic: {topic}. Journal: {journal}. ONLY cite these REAL papers:\n{citation_bank}\nWrite Methodology (1000 words) with subheadings 3.1-3.4 (design, sampling, measures, CMB).",
            "4. DATA ANALYSIS & RESULTS": f"Senior professor. Topic: {topic}. Journal: {journal}. ONLY cite these REAL papers:\n{citation_bank}\nWrite Results (1000 words) with subheadings 4.1-4.3. Include Markdown tables (use | pipes) for reliability, validity, path coefficients.",
            "5. DISCUSSION & CONCLUSION": f"Senior professor. Topic: {topic}. Journal: {journal}. ONLY cite these REAL papers:\n{citation_bank}\nWrite Discussion (1000 words) with subheadings 5.1-5.5 (findings, implications, limitations, conclusion)."
        }
        sections = {}
        for i, (h, p) in enumerate(prompts.items()):
            status.text(f"✍️ Writing {h}...")
            sections[h] = generate_section(client, p)
            bar.progress(10 + (i+1)*16)
        status.text("📄 Compiling Word document...")
        doc = Document()
        doc.add_heading(f"Research Paper: {topic}", level=0)
        doc.add_paragraph(f"Target Journal: {journal} | Target Length: {word_count} words")
        doc.add_paragraph("-"*40)
        for h, text in sections.items():
            doc.add_heading(h, level=1)
            write_section_to_doc(doc, text)
        doc.add_heading("REFERENCES", level=1)
        for r in real_refs: doc.add_paragraph(r)
        buf = io.BytesIO(); doc.save(buf); buf.seek(0)
        bar.progress(100); status.text("✅ Done!")
        st.download_button("⬇️ Download Word Document", buf,
            file_name=f"{topic[:20].replace(' ','_')}_ResearchBot.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")