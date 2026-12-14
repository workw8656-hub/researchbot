import streamlit as st
import requests, time, io, re
from google import genai
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

st.set_page_config(page_title="ResearchBot Pro", layout="wide", page_icon="🎓")
st.title("🎓 ResearchBot Pro Edition")
st.caption("Peer-reviewed academic papers with REAL, recent, verifiable citations.")

st.sidebar.header("⚙️ Settings")
api_key = st.sidebar.text_input("Google AI API Key", type="password")
st.sidebar.info("Free key: aistudio.google.com/app/apikey")

# ---------- 1. REAL REFERENCES (with relevance filter) ----------
STOP = {"the","of","a","an","and","or","to","in","on","for","with","impact","effect",
"study","analysis","research","paper","journal","new","what","makes","how","why","its",
"workplace","productivity","management","business","organization","employee","employees",
"digital","technology","system","systems","data","information","behavior","behaviour",
"intention","adoption","consumption","focus","daily","good","effects","role","model"}

def get_real_references(topic, min_year=2020, count=40):
    params = {"query.bibliographic": topic, "rows": count,
              "filter": f"from-pub-date:{min_year}-01-01,type:journal-article",
              "sort":"relevance","order":"desc"}
    try:
        r = requests.get("https://api.crossref.org/works", params=params,
                         headers={"User-Agent":"ResearchBot/1.0 (mailto:you@example.com)"}, timeout=30)
        r.raise_for_status(); items = r.json()["message"]["items"]
    except Exception:
        return [], "Error fetching references."
    kw = [w for w in re.findall(r"[a-zA-Z]{4,}", topic.lower()) if w not in STOP]
    cards = []
    for it in items:
        title = (it.get("title") or [""])[0]
        blob = (title + " " + it.get("abstract","")).lower()
        hits = sum(1 for k in kw if k in blob)
        if hits < 1:           # must contain at least ONE real topic word
            continue
        authors = it.get("author", []); parts=[]; fams=[]
        for a in authors:
            fam=a.get("family",""); giv=a.get("given","")
            ini="".join(p[0]+"." for p in giv.split() if p)
            if fam: fams.append(fam)
            parts.append(f"{fam}, {ini}" if (fam and ini) else fam)
        if not fams: continue
        astr = ", ".join(parts[:-1])+", & "+parts[-1] if len(parts)>1 else (parts[0] if parts else "")
        if not astr: continue
        dp=it.get("issued",{}).get("date-parts",[]); year=str(dp[0][0]) if dp and dp[0] else ""
        cards.append({"sk":(fams[0].lower(),year),"author":astr,"year":year,"title":title,
            "journal":(it.get("container-title") or [""])[0],"vol":it.get("volume",""),
            "issue":it.get("issue",""),"page":it.get("page",""),"doi":it.get("DOI","")})
    cards.sort(key=lambda c:c["sk"]); cards=cards[:15]
    if not cards: cards=[]  # fallback handled below
    def fmt(c):
        s=f"{c['author']} ({c['year']}). {c['title']}. {c['journal']}"
        if c["vol"]: s+=f", {c['vol']}"
        if c["issue"]: s+=f"({c['issue']})"
        if c["page"]: s+=f", {c['page']}"
        if c["doi"]: s+=f". https://doi.org/{c['doi']}"
        return s
    bank = "\n".join(f"- {fmt(c)}" for c in cards) if cards else "No references found."
    return cards, bank

# ---------- 2. WORD HELPERS ----------
def clean(s):  # remove #, **, <b>, <i>
    s=re.sub(r'^#+\s*','',s.strip()); s=re.sub(r'<[^>]+>','',s); return s.replace('**','').strip()

def add_inline(p, text, size=12):
    for part in re.split(r'(\*\*.+?\*\*|<b>.+?</b>|\*[^*]+?\*|<i>.+?</i>)', text):
        if not part: continue
        if part.startswith('**') and part.endswith('**'): r=p.add_run(part[2:-2]); r.bold=True
        elif part.startswith('<b>') and part.endswith('</b>'): r=p.add_run(part[3:-4]); r.bold=True
        elif part.startswith('*') and part.endswith('*'): r=p.add_run(part[1:-1]); r.italic=True
        elif part.startswith('<i>') and part.endswith('</i>'): r=p.add_run(part[3:-4]); r.italic=True
        else: r=p.add_run(part)
        r.font.name='Times New Roman'; r.font.size=Pt(size)

def add_title(doc,t):
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_after=Pt(12)
    r=p.add_run(t); r.bold=True; r.font.size=Pt(16); r.font.name='Times New Roman'

def add_meta(doc,t):
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_after=Pt(20)
    r=p.add_run(t); r.font.size=Pt(10); r.font.name='Times New Roman'; r.italic=True

def add_heading_styled(doc,t,level):
    h=doc.add_heading(t,level=level)
    for r in h.runs:
        r.font.name='Times New Roman'; r.font.color.rgb=RGBColor(0,0,0)
        r.font.size=Pt(14 if level==1 else 12)

def add_body(doc,t):
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.space_after=Pt(6); p.paragraph_format.line_spacing=1.15
    add_inline(p,t)

def add_caption(doc,t,italic=False):
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before=Pt(10); p.paragraph_format.space_after=Pt(4)
    r=p.add_run(t); r.bold=not italic; r.italic=italic; r.font.size=Pt(11); r.font.name='Times New Roman'

def add_table(doc,lines):
    data=[]
    for ln in lines:
        if re.match(r'^\s*\|[\s\-:]+\|',ln): continue
        cells=[re.sub(r'<[^>]+>','',c).replace('**','').strip() for c in ln.strip('|').split('|')]
        if cells: data.append(cells)
    if not data: return
    t=doc.add_table(rows=len(data),cols=len(data[0])); t.style='Table Grid'
    for i,row in enumerate(data):
        for j,txt in enumerate(row):
            if j<len(data[0]):
                c=t.cell(i,j); c.text=txt
                for pp in c.paragraphs:
                    pp.alignment=WD_ALIGN_PARAGRAPH.CENTER
                    for r in pp.runs:
                        r.font.name='Times New Roman'; r.font.size=Pt(10)
                        if i==0: r.bold=True

def write_section(doc,text):
    buf=[]; first=True; in_refs=False
    for raw in text.split('\n'):
        s=raw.strip()
        if s.startswith('|') and s.endswith('|'): buf.append(raw); continue
        if buf: add_table(doc,buf); buf=[]
        if not s: continue
        if s.startswith('#'):
            c=clean(s)
            if re.match(r'(?i)^table\s+\d',c): add_caption(doc,c); continue
            if first and s.startswith('# ') and not s.startswith('## '): first=False; continue
            first=False
            lvl=3 if s.startswith('###') else 2
            add_heading_styled(doc,c,lvl)
            in_refs = 'reference' in c.lower()
            continue
        if re.match(r'^\*?\*?Table\s+\d',s): add_caption(doc,clean(s)); continue
        if s.startswith('*') and s.endswith('*') and not s.startswith('**'):
            add_caption(doc,s.strip('*'),italic=True); continue
        if in_refs and (s.startswith('-') or s.startswith('*')) and re.search(r'\(\d{4}',s):
            continue
        first=False; add_body(doc,s)
    if buf: add_table(doc,buf)

def build_references(doc,cards):
    doc.add_heading("REFERENCES",level=1)
    for c in cards:
        p=doc.add_paragraph()
        p.paragraph_format.left_indent=Inches(0.5); p.paragraph_format.first_line_indent=Inches(-0.5)
        p.paragraph_format.space_after=Pt(6)
        r1=p.add_run(f"{c['author']} ({c['year']}). {c['title']}. ")
        j=f"{c['journal']}"+(f", {c['vol']}" if c['vol'] else "")
        r2=p.add_run(j); r2.italic=True
        tail=""
        if c['issue']: tail+=f"({c['issue']})"
        if c['page']: tail+=f", {c['page']}"
        if c['doi']: tail+=f". https://doi.org/{c['doi']}"
        r3=p.add_run(tail)
        for r in (r1,r2,r3): r.font.name='Times New Roman'; r.font.size=Pt(11)

def gen(client,prompt):
    for _ in range(3):
        try: return client.models.generate_content(model='gemini-3.5-flash-lite',contents=prompt).text
        except Exception as e:
            if '503' in str(e) or 'UNAVAILABLE' in str(e): time.sleep(10)
            else: return f"Error: {e}"
    return "Failed after retries."

# ---------- 3. FORM ----------
with st.form("f"):
    st.subheader("1. Define Your Research")
    c1,c2=st.columns(2)
    with c1:
        topic=st.text_input("Research Topic","The impact of daily coffee consumption on workplace productivity")
        target_journal=st.text_input("Target Journal Style","Istanbul Management Journal")
    with c2:
        word_count=st.text_input("Target Word Count","6000")
        rtype=st.selectbox("Research Type",["Secondary (Existing Data)","Primary (New Survey)"])
    go=st.form_submit_button("🚀 Generate Academic Paper",type="primary")

if go:
    if not api_key: st.error("⚠️ Paste your API key in the sidebar first."); st.stop()
    bar=st.progress(0); status=st.empty()
    status.text("🔍 Fetching REAL citations from CrossRef...")
    cards,bank=get_real_references(topic)
    if not cards:
        status.text("⚠️ Filter too strict, using top results...")
        cards,bank=get_real_references(topic,min_year=2018,count=60)
    bar.progress(10)
    client=genai.Client(api_key=api_key)
    RULE=f"CRITICAL: ONLY cite papers from this REAL bank. Never invent authors/years/DOIs. Do NOT output a References/bibliography list at the end of your section — only in-text citations.\nREAL SOURCE BANK:\n{bank}\n\n"
    P={
     "1. ABSTRACT & INTRODUCTION":RULE+f"Senior professor. Topic: {topic}. Journal: {target_journal}. Write a Structured Abstract (Purpose, Design, Findings, Originality) + Introduction (~800 words, RQs, theory, contributions).",
     "2. LITERATURE REVIEW":RULE+f"Senior professor. Topic: {topic}. Journal: {target_journal}. Write Literature Review (~1500 words) with subheadings 2.1, 2.2, 2.3.",
     "3. METHODOLOGY":RULE+f"Senior professor. Topic: {topic}. Journal: {target_journal}. Research type: {rtype}. Write Methodology (~1000 words) with subheadings 3.1-3.4 (design, sampling, measures, CMB).",
     "4. DATA ANALYSIS & RESULTS":RULE+f"Senior professor. Topic: {topic}. Journal: {target_journal}. Write Results (~1000 words) with subheadings 4.1-4.3. Include Markdown tables using | pipes, each preceded by a line like **Table 1** then an italic caption.",
     "5. DISCUSSION & CONCLUSION":RULE+f"Senior professor. Topic: {topic}. Journal: {target_journal}. Write Discussion (~1000 words) with subheadings 5.1-5.5."
    }
    secs={}
    for i,(h,pr) in enumerate(P.items()):
        status.text(f"✍️ Writing {h}..."); secs[h]=gen(client,pr); bar.progress(10+(i+1)*16)
    status.text("📄 Compiling Word document...")
    doc=Document()
    for sec in doc.sections:
        sec.top_margin=sec.bottom_margin=Inches(1); sec.left_margin=sec.right_margin=Inches(1.25)
    add_title(doc,f"Research Paper: {topic}")
    add_meta(doc,f"Target Journal: {target_journal} | Target Length: {word_count} words")
    for h,t in secs.items():
        add_heading_styled(doc,h,1); write_section(doc,t)
    build_references(doc,cards)
    buf=io.BytesIO(); doc.save(buf); buf.seek(0)
    bar.progress(100); status.text("✅ Done!")
    st.download_button("⬇️ Download Word Document",buf,
        file_name=f"{topic[:20].replace(' ','_')}_ResearchBot.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
