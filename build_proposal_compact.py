from pathlib import Path
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Inches, Pt
from urllib.request import Request, urlopen
import csv, json, re

ROOT = Path(r'D:\codex\gdm')
SRC = ROOT / 'AI_Integrated_STEM_Proposal_Draft_Updated.docx'
OUT = ROOT / 'AI_Integrated_STEM_Proposal_Ch1_Ch3_Siti_Zaleha_Binti_Jusoh.docx'
MATRIX = ROOT / r'ref\slr_outputs\gdm_downloaded_articles_slr_matrix.csv'
CACHE = ROOT / r'ref\slr_outputs\proposal_bibliography_cache.json'

src = Document(SRC)
with MATRIX.open('r', encoding='utf-8-sig', newline='') as f:
    rows = [r for r in csv.DictReader(f) if r['Relevance to Proposed Study'] in ('High','Medium')]
seen = {}
for row in rows:
    doi = row['DOI'].strip().lower()
    if doi and doi not in seen:
        seen[doi] = row
rows = list(seen.values())

def sg(row, key, default=''):
    return (row.get(key) or default).strip()

def filt(pred):
    return [r for r in rows if pred(r)]

def anyin(text, needles):
    text = text.lower()
    return any(n.lower() in text for n in needles)

def surname(name):
    name = re.sub(r'\s+', ' ', name.strip())
    return (name.split(' ')[-1].strip(',.;') if name else 'Unknown') or 'Unknown'

def citekey(row):
    authors = [a.strip() for a in row['Authors'].split(';') if a.strip()]
    year = sg(row, 'Year', 'n.d.')
    if not authors:
        return f"{sg(row,'Title').split(' ')[0]}, {year}"
    if len(authors) == 1:
        return f"{surname(authors[0])}, {year}"
    if len(authors) == 2:
        return f"{surname(authors[0])} & {surname(authors[1])}, {year}"
    return f"{surname(authors[0])} et al., {year}"

def sortrows(seq):
    return sorted(seq, key=lambda r: (citekey(r).lower(), sg(r,'Title').lower()))

def cite(seq):
    uniq = {}
    for row in seq:
        uniq[row['DOI'].strip().lower()] = row
    return '(' + '; '.join(citekey(r) for r in sortrows(uniq.values())) + ')'

def chunks(seq, n):
    return [seq[i:i+n] for i in range(0, len(seq), n)]

def addp(doc, text, style='Normal'):
    p = doc.add_paragraph(style=style)
    p.add_run(text)
    return p

def add_title_page(doc):
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run('RESEARCH PROPOSAL\n\nDevelopment and Evaluation of an AI-Integrated STEM Curriculum Module and Teacher Readiness Instrument to Enhance Primary School Pupils’ Critical and Creative Thinking Skills')
    r.bold = True; r.font.name = 'Times New Roman'; r._element.rPr.rFonts.set(qn('w:eastAsia'), 'Times New Roman'); r.font.size = Pt(16)
    doc.add_paragraph('')
    p2 = doc.add_paragraph(); p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r2 = p2.add_run('Prepared by\nSiti Zaleha Binti Jusoh')
    r2.font.name = 'Times New Roman'; r2._element.rPr.rFonts.set(qn('w:eastAsia'), 'Times New Roman'); r2.font.size = Pt(14)
    doc.add_page_break()
ai_rows = filt(lambda r: sg(r,'AI Focus') != 'Not clearly extracted')
primary_rows = filt(lambda r: sg(r,'Education Level') == 'Primary / Elementary')
critical_rows = filt(lambda r: sg(r,'Critical Thinking Alignment') != 'Not central')
creative_rows = filt(lambda r: sg(r,'Creative Thinking Alignment') != 'Not central')
readiness_rows = filt(lambda r: not anyin(sg(r,'Teacher Readiness Focus'), ['Indirect / Not central']))
instrument_rows = filt(lambda r: sg(r,'Theme Cluster') == 'Instrument Development')
intervention_rows = filt(lambda r: anyin(sg(r,'Study Design'), ['Intervention / Experimental']))
module_rows = filt(lambda r: anyin(sg(r,'Title'), ['module','project','inquiry','learning model','program','robotics','science worksheets','game-based']) or anyin(sg(r,'Study Design'), ['Intervention / Experimental']))
review_rows = filt(lambda r: sg(r,'Theme Cluster') == 'Review / Synthesis')
primary_ai_rows = filt(lambda r: sg(r,'Education Level') == 'Primary / Elementary' and sg(r,'AI Focus') != 'Not clearly extracted')

ordered_all = sortrows(rows)
covered = set()
def remember(seq):
    for r in seq:
        covered.add(r['DOI'].strip().lower())

synthesis_groups = [
    ('Recent AI-, AI-literacy-, and AI-readiness-related studies informing this proposal include ', ai_rows[:18]),
    ('Primary-school, STEM, and teacher-development studies relevant to the proposal include ', sortrows(primary_rows + primary_ai_rows)[:18]),
    ('Studies linking the proposal to critical-thinking outcomes include ', critical_rows[:18]),
    ('Studies linking the proposal to creative-thinking outcomes include ', creative_rows[:18]),
    ('Studies informing curriculum design, intervention structure, and module development include ', sortrows(module_rows + intervention_rows)[:18]),
    ('Studies informing teacher readiness and instrument validation include ', sortrows(readiness_rows + instrument_rows)[:18]),
]
for _, grp in synthesis_groups:
    remember(grp)
leftover = [r for r in ordered_all if r['DOI'].strip().lower() not in covered]
leftover_chunks = chunks(leftover, 10)

injections = {
    158: ['This literature review is grounded in the downloaded studies that most directly match the proposed topic, including work on AI literacy, teacher readiness, STEM integration, critical thinking, creative thinking, curriculum design, and measurement development ' + cite(review_rows[:12] + ai_rows[:10] + readiness_rows[:10]) + '.'],
    163: ['Representative AI-in-education studies from the downloaded set include ' + cite(ai_rows[:14]) + '.'],
    167: ['Representative STEM- and primary-focused studies from the downloaded set include ' + cite(sortrows(primary_rows + primary_ai_rows)[:14]) + '.'],
    171: ['Downloaded studies that specifically inform AI-integrated STEM learning and classroom implementation include ' + cite(sortrows(primary_ai_rows + module_rows + intervention_rows)[:16]) + '.'],
    176: ['Downloaded studies that inform the treatment of critical thinking in this proposal include ' + cite(critical_rows[:16]) + '.'],
    181: ['Downloaded studies that inform the treatment of creative thinking in this proposal include ' + cite(creative_rows[:16]) + '.'],
    186: ['Downloaded studies that inform teacher readiness, competence, self-efficacy, and professional development in this proposal include ' + cite(readiness_rows[:18]) + '.'],
    191: ['Downloaded intervention and curriculum-design studies that support the module-development component include ' + cite(sortrows(module_rows + intervention_rows)[:18]) + '.'],
    196: ['Downloaded validation-oriented studies that support the instrument-development component include ' + cite(instrument_rows[:14]) + '.'],
    210: [text + cite(group) + '.' for text, group in synthesis_groups] + ['Additional related downloaded studies include ' + cite(group) + '.' for group in leftover_chunks],
    217: ['Methodologically, the present proposal is informed by downloaded studies that used intervention, mixed-methods, readiness, and validation designs ' + cite(sortrows(intervention_rows + instrument_rows + readiness_rows)[:18]) + '.'],
    221: ['The proposed quasi-experimental and developmental orientation is consistent with related downloaded studies on intervention evaluation, pilot testing, and teacher-learning outcomes ' + cite(intervention_rows[:18]) + '.'],
    230: ['Expert validation and phased refinement are also consistent with the downloaded studies on AI literacy scales, competence measures, and educational intervention design ' + cite(sortrows(instrument_rows + module_rows)[:16]) + '.'],
    295: ['The emphasis on validity, reliability, and construct analysis in this proposal is supported by downloaded validation studies ' + cite(instrument_rows[:16]) + '.'],
    309: ['The planned inferential analyses are aligned with the analytical tendencies visible in the downloaded quantitative and mixed-methods studies ' + cite(sortrows(filt(lambda r: anyin(sg(r,'Study Design'), ['Quantitative','Mixed','Qualitative'])))[:18]) + '.'],
}

doc = Document()
for style_name in ['Normal','Title','Heading 1','Heading 2','Heading 3','List Bullet','List Number']:
    style = doc.styles[style_name]
    style.font.name = 'Times New Roman'
    style._element.rPr.rFonts.set(qn('w:eastAsia'), 'Times New Roman')
doc.styles['Normal'].font.size = Pt(12)
for sec in doc.sections:
    sec.top_margin = Inches(1)
    sec.bottom_margin = Inches(1)
    sec.left_margin = Inches(1.25)
    sec.right_margin = Inches(1)
add_title_page(doc)
for idx in range(90, 316):
    src_p = src.paragraphs[idx]
    text = src_p.text
    style = src_p.style.name if src_p.style else 'Normal'
    addp(doc, text, style)
    if idx in injections:
        for extra in injections[idx]:
            addp(doc, extra, 'Normal')

doc.add_page_break()
addp(doc, 'References', 'Heading 1')
cache = json.loads(CACHE.read_text(encoding='utf-8')) if CACHE.exists() else {}
for row in ordered_all:
    doi = row['DOI'].strip().lower()
    if doi in cache:
        continue
    try:
        req = Request('https://doi.org/' + doi, headers={'Accept': 'text/x-bibliography; style=apa'})
        with urlopen(req, timeout=30) as resp:
            text = resp.read().decode('utf-8', 'replace').strip()
        cache[doi] = ' '.join(text.split()) if text else ''
    except Exception:
        authors = [a.strip() for a in row['Authors'].split(';') if a.strip()]
        if len(authors) > 1:
            author_text = '; '.join(authors)
        elif authors:
            author_text = authors[0]
        else:
            author_text = 'Unknown'
        cache[doi] = f"{author_text} ({sg(row,'Year','n.d.')}). {sg(row,'Title')}. {sg(row,'Source')}. https://doi.org/{doi}"
CACHE.write_text(json.dumps(cache, indent=2, ensure_ascii=False), encoding='utf-8')
refs = sorted({cache[r['DOI'].strip().lower()] for r in ordered_all})
for ref in refs:
    p = addp(doc, ref, 'Normal')
    p.paragraph_format.left_indent = Inches(0.5)
    p.paragraph_format.first_line_indent = Inches(-0.5)

doc.save(OUT)
print(OUT)
