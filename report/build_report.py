"""Builds the Major Project Progress Report (.docx) following the GEU B.Tech CSE report guidelines.
Run from the project root:
    .venv/Scripts/python.exe report/make_figures.py
    uv run --no-project --with python-docx python report/build_report.py
"""
import re
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

ROOT = Path(__file__).resolve().parents[1]
FIG = ROOT / "report" / "figures"
OUT = ROOT / "report" / "Major_Project_Progress_Report_MP2026CSE09.docx"
TNR = "Times New Roman"
TEXT_W = 6.0  # inches: A4 width 8.27 - 1.25 - 1.0

doc = Document()

# ---------------------------------------------------------------- page setup and styles
sec = doc.sections[0]
sec.page_width, sec.page_height = Inches(8.27), Inches(11.69)
sec.left_margin, sec.right_margin = Inches(1.25), Inches(1.0)
sec.top_margin = sec.bottom_margin = Inches(0.75)
sec.different_first_page_header_footer = True


def set_font(style, size, bold=False, italic=False):
    style.font.name, style.font.size, style.font.bold, style.font.italic = TNR, Pt(size), bold, italic
    style.font.color.rgb = RGBColor(0, 0, 0)
    rpr = style.element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts"); rpr.append(rf)
    for a in list(rf.attrib):
        del rf.attrib[a]
    for a in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rf.set(qn(a), TNR)


normal = doc.styles["Normal"]
set_font(normal, 12)
normal.paragraph_format.line_spacing = 1.5
normal.paragraph_format.space_after = Pt(6)
normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

for name, size, align, before, after in (("Heading 1", 18, WD_ALIGN_PARAGRAPH.CENTER, 6, 18),
                                         ("Heading 2", 14, WD_ALIGN_PARAGRAPH.LEFT, 12, 6),
                                         ("Heading 3", 12, WD_ALIGN_PARAGRAPH.LEFT, 10, 4)):
    st = doc.styles[name]
    set_font(st, size, bold=True)
    pf = st.paragraph_format
    pf.alignment, pf.space_before, pf.space_after, pf.keep_with_next = align, Pt(before), Pt(after), True
    pf.line_spacing = 1.15
for name in ("List Bullet", "List Number"):
    set_font(doc.styles[name], 12)
    doc.styles[name].paragraph_format.line_spacing = 1.5
    doc.styles[name].paragraph_format.space_after = Pt(3)


# ---------------------------------------------------------------- helpers
CITED = []


def cite(text):
    """Replaces {key} with [n]; references are numbered in order of first citation."""
    def num(m):
        if m.group(1) not in CITED:
            CITED.append(m.group(1))
        return f"[{CITED.index(m.group(1)) + 1}]"
    return re.sub(r"\{([a-z0-9]+)\}", num, text)


def runs(p, text, size=None, bold=False):
    """Adds text with **bold** and *italic* markup and {key} citations."""
    text = cite(text)
    for part in re.split(r"(\*\*.+?\*\*|\*[^*]+?\*)", text):
        if not part:
            continue
        if part.startswith("**"):
            r = p.add_run(part[2:-2]); r.bold = True
        elif part.startswith("*"):
            r = p.add_run(part[1:-1]); r.italic = True
            r.bold = bold or None
        else:
            r = p.add_run(part); r.bold = bold or None
        if size:
            r.font.size = Pt(size)
    return p


def P(text, align=None, size=None, bold=False, after=None, before=None, keep=False):
    p = doc.add_paragraph()
    runs(p, text, size, bold)
    if align is not None:
        p.alignment = align
    if after is not None:
        p.paragraph_format.space_after = Pt(after)
    if before is not None:
        p.paragraph_format.space_before = Pt(before)
    if keep:
        p.paragraph_format.keep_with_next = True
    return p


def bullets(items, style="List Bullet"):
    for it in items:
        p = doc.add_paragraph(style=style)
        runs(p, it)
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY


def page_break():
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)


def chapter(num, title):
    p = doc.add_paragraph()
    p.paragraph_format.page_break_before = True
    p.paragraph_format.keep_with_next = True
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = p.add_run(f"CHAPTER {num}"); r.bold = True; r.font.size = Pt(16)
    doc.add_heading(title, level=1)


def unnumbered(title):
    h = doc.add_heading(title, level=1)
    h.paragraph_format.page_break_before = True


def H2(t):
    doc.add_heading(t, level=2)


def H3(t):
    doc.add_heading(t, level=3)


def caption(text, keep=False):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(10)
    p.paragraph_format.keep_with_next = keep
    r = p.add_run(text); r.bold = True; r.font.size = Pt(10)


def shade(cell, hex_fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), hex_fill)
    tcPr.append(shd)


def table(cap, header, rows, widths, size=10.5, first_bold=False):
    caption(cap, keep=True)
    t = doc.add_table(rows=1 + len(rows), cols=len(header))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, row in enumerate([header] + rows):
        for j, val in enumerate(row):
            c = t.cell(i, j)
            c.width = Inches(widths[j])
            p = c.paragraphs[0]
            p.paragraph_format.line_spacing = 1.0
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.space_before = Pt(2)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if (i == 0 or re.fullmatch(r"[\d.,±%/ —*()-]*", str(val).replace('**', ''))) and j > 0 else WD_ALIGN_PARAGRAPH.LEFT
            runs(p, str(val), size, bold=(i == 0) or (first_bold and j == 0))
            if i == 0:
                shade(c, "D9D9D9")
        # keep rows together with the caption on one page where possible
        for c in t.rows[i].cells:
            for p in c.paragraphs:
                p.paragraph_format.keep_with_next = i < len(rows)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return t


def figure(path, cap, width=TEXT_W):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.line_spacing = 1.0
    p.add_run().add_picture(str(path), width=Inches(width))
    caption(cap)


def equation(text, num):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    ts = p.paragraph_format.tab_stops
    ts.add_tab_stop(Inches(TEXT_W / 2), WD_TAB_ALIGNMENT.CENTER)
    ts.add_tab_stop(Inches(TEXT_W), WD_TAB_ALIGNMENT.RIGHT)
    p.add_run("\t")
    for part in re.split(r"(\*[^*]+?\*)", text):
        if part.startswith("*"):
            r = p.add_run(part[1:-1]); r.italic = True
        elif part:
            p.add_run(part)
    p.add_run(f"\t({num})")


def field(paragraph, instr):
    r = paragraph.add_run()
    b = OxmlElement("w:fldChar"); b.set(qn("w:fldCharType"), "begin")
    i = OxmlElement("w:instrText"); i.set(qn("xml:space"), "preserve"); i.text = instr
    s = OxmlElement("w:fldChar"); s.set(qn("w:fldCharType"), "separate")
    t = OxmlElement("w:t"); t.text = "Right-click and choose Update Field to build the table of contents."
    e = OxmlElement("w:fldChar"); e.set(qn("w:fldCharType"), "end")
    for el in (b, i, s, t, e):
        r._r.append(el)


# footer: "<n> | Page" as in the template, not on the cover
fp = sec.footer.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
r = fp.add_run()
for typ, txt in (("begin", None), (None, "PAGE"), ("end", None)):
    if typ:
        el = OxmlElement("w:fldChar"); el.set(qn("w:fldCharType"), typ)
    else:
        el = OxmlElement("w:instrText"); el.set(qn("xml:space"), "preserve"); el.text = txt
    r._r.append(el)
fp.add_run(" | Page")
for rr in fp.runs:
    rr.font.size = Pt(10); rr.font.name = TNR

# ask Word to refresh fields (TOC, page numbers) when the file is opened
settings = doc.settings.element
uf = OxmlElement("w:updateFields"); uf.set(qn("w:val"), "true"); settings.append(uf)

C = WD_ALIGN_PARAGRAPH.CENTER
TITLE = "Multimodal ECG-Based Automated Arrhythmia Classification"
TEAM = [("Manish Kumar Gupta", "GE-232023442"), ("Sparsh Singh", "GE-242024329"),
        ("Aditya Nandan", "GE-232023198"), ("Mohammad Shahnawaz Khan", "GE-232023455")]

# ---------------------------------------------------------------- cover page
for text, size, bold, before in (("A Major Project Progress Report", 16, True, 24), ("On", 13, False, 6),
                                 (TITLE, 20, True, 12),
                                 ("Submitted in partial fulfilment of the requirement for the award of the degree of", 12, False, 24),
                                 ("BACHELOR OF TECHNOLOGY", 14, True, 6), ("IN", 12, False, 0),
                                 ("COMPUTER SCIENCE & ENGINEERING", 14, True, 0),
                                 ("Under the Guidance of", 12, False, 24), ("Mr. Yogesh Lohumi", 13, True, 0),
                                 ("Assistant Professor", 12, False, 0),
                                 ("Project Team ID: MP2026CSE09", 12, True, 18), ("Submitted By", 12, False, 18)):
    p = P(text, align=C, size=size, bold=bold, before=before, after=0)
for n, e in TEAM:
    p = doc.add_paragraph(); p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.tab_stops.add_tab_stop(Inches(TEXT_W), WD_TAB_ALIGNMENT.RIGHT)
    p.paragraph_format.left_indent = Inches(0.4); p.paragraph_format.right_indent = Inches(0.4)
    runs(p, f"{n}\tEnrollment No.: {e}")
for text, size, bold, before in (("DEPARTMENT OF COMPUTER SCIENCE & ENGINEERING", 13, True, 30),
                                 ("GRAPHIC ERA DEEMED TO BE UNIVERSITY", 13, True, 0), ("DEHRADUN", 13, True, 0),
                                 ("DECEMBER 2026", 12, True, 6)):
    P(text, align=C, size=size, bold=bold, before=before, after=0)

# ---------------------------------------------------------------- certificate
names = ", ".join(f"{n} ({e})" for n, e in TEAM)
for supervisor in ("Mr. Yogesh Lohumi", "Mr. Rehan"):  # one certificate page per supervisor
    page_break()
    P("CERTIFICATE", align=C, size=16, bold=True, after=24)
    P(f"This is to certify that the project report entitled “{TITLE}” is being submitted by {names} for the partial "
      "fulfillment of the requirement for the award of the degree of B. Tech-CSE in Department of Computer Science & Engineering, "
      "Graphic Era Deemed to be University, Dehradun, and is a record of their own work carried out under my supervision. The matter "
      "embodied in the report has not been submitted in any other university or institution for the award of any degree.")
    for text, before in ((supervisor, 96), ("Assistant Professor", 0), ("Department of Computer Science and Engineering,", 0),
                         ("Graphic Era Deemed to be University, Dehradun, India.", 0)):
        P(text, align=WD_ALIGN_PARAGRAPH.LEFT, before=before, after=0, bold=(before > 0))

# ---------------------------------------------------------------- declaration
page_break()
P("DECLARATION", align=C, size=16, bold=True, after=24)
P(f"We hereby declare that the project report entitled “{TITLE}” is being submitted for the partial fulfillment of the "
  "requirement for the award of the degree of B. Tech-CSE in Department of Computer Science & Engineering, Graphic Era Deemed "
  "to be University, Dehradun, is our original work and has not been submitted to any other university or institution for the "
  "award of any degree or diploma.")
P("", after=36)
for n, e in TEAM:
    p = doc.add_paragraph(); p.paragraph_format.space_after = Pt(30)
    p.paragraph_format.tab_stops.add_tab_stop(Inches(TEXT_W), WD_TAB_ALIGNMENT.RIGHT)
    runs(p, f"{n} ({e})\tSignature")

# ---------------------------------------------------------------- table of contents
page_break()
P("TABLE OF CONTENTS", align=C, size=16, bold=True, after=18)
tp = doc.add_paragraph(); tp.alignment = WD_ALIGN_PARAGRAPH.LEFT
field(tp, 'TOC \\o "1-2" \\h \\z \\u')

REFS = {
    "moody": "G. B. Moody and R. G. Mark, “The impact of the MIT-BIH Arrhythmia Database,” IEEE Eng. Med. Biol. Mag., vol. 20, no. 3, pp. 45–50, May 2001.",
    "physionet": "A. L. Goldberger et al., “PhysioBank, PhysioToolkit, and PhysioNet: Components of a new research resource for complex physiologic signals,” Circulation, vol. 101, no. 23, pp. e215–e220, 2000.",
    "aami": "ANSI/AAMI EC57:2012, Testing and Reporting Performance Results of Cardiac Rhythm and ST Segment Measurement Algorithms. Arlington, VA, USA: Association for the Advancement of Medical Instrumentation, 2012.",
    "dechazal": "P. de Chazal, M. O'Dwyer, and R. B. Reilly, “Automatic classification of heartbeats using ECG morphology and heartbeat interval features,” IEEE Trans. Biomed. Eng., vol. 51, no. 7, pp. 1196–1206, Jul. 2004.",
    "vaswani": "A. Vaswani et al., “Attention is all you need,” in Proc. Adv. Neural Inf. Process. Syst. (NeurIPS), vol. 30, 2017, pp. 5998–6008.",
    "mamba": "A. Gu and T. Dao, “Mamba: Linear-time sequence modeling with selective state spaces,” arXiv:2312.00752, 2023.",
    "superlet": "V. V. Moca, H. Bârzan, A. Nagy-Dăbâcan, and R. C. Mureșan, “Time-frequency super-resolution with superlets,” Nature Commun., vol. 12, art. no. 337, 2021.",
    "kiranyaz": "S. Kiranyaz, T. Ince, and M. Gabbouj, “Real-time patient-specific ECG classification by 1-D convolutional neural networks,” IEEE Trans. Biomed. Eng., vol. 63, no. 3, pp. 664–675, 2016.",
    "acharya": "U. R. Acharya et al., “A deep convolutional neural network model to classify heartbeats,” Comput. Biol. Med., vol. 89, pp. 389–396, 2017.",
    "mamba2": "T. Dao and A. Gu, “Transformers are SSMs: Generalized models and efficient algorithms through structured state space duality,” in Proc. 41st Int. Conf. Mach. Learn. (ICML), PMLR, vol. 235, 2024, pp. 10041–10071.",
    "vim": "L. Zhu, B. Liao, Q. Zhang, X. Wang, W. Liu, and X. Wang, “Vision Mamba: Efficient visual representation learning with bidirectional state space model,” in Proc. 41st Int. Conf. Mach. Learn. (ICML), PMLR, vol. 235, 2024, pp. 62429–62442.",
    "cwt": "C. Torrence and G. P. Compo, “A practical guide to wavelet analysis,” Bull. Amer. Meteorol. Soc., vol. 79, no. 1, pp. 61–78, 1998.",
    "focal": "T.-Y. Lin, P. Goyal, R. Girshick, K. He, and P. Dollár, “Focal loss for dense object detection,” in Proc. IEEE Int. Conf. Comput. Vis. (ICCV), 2017, pp. 2980–2988.",
    "incart": "St Petersburg INCART 12-lead Arrhythmia Database. PhysioNet. [Online]. Available: https://physionet.org/content/incartdb/1.0.0/",
    "ptbxl": "P. Wagner et al., “PTB-XL, a large publicly available electrocardiography dataset,” Sci. Data, vol. 7, art. no. 154, 2020.",
    "adamw": "I. Loshchilov and F. Hutter, “Decoupled weight decay regularization,” in Proc. Int. Conf. Learn. Represent. (ICLR), 2019.",
    "donoho": "D. L. Donoho and I. M. Johnstone, “Ideal spatial adaptation by wavelet shrinkage,” Biometrika, vol. 81, no. 3, pp. 425–455, 1994.",
    "wangcwt": "T. Wang, C. Lu, Y. Sun, M. Yang, C. Liu, and C. Ou, “Automatic ECG classification using continuous wavelet transform and convolutional neural network,” Entropy, vol. 23, no. 1, art. no. 119, 2021, doi: 10.3390/e23010119.",
    "zhangadv": "J. Zhang, A. Liu, D. Liang, X. Chen, and M. Gao, “Interpatient ECG heartbeat classification with an adversarial convolutional neural network,” J. Healthc. Eng., vol. 2021, art. no. 9946596, 2021, doi: 10.1155/2021/9946596.",
    "farag": "M. M. Farag, “A tiny matched filter-based CNN for inter-patient ECG classification and arrhythmia detection at the edge,” Sensors, vol. 23, no. 3, art. no. 1365, 2023, doi: 10.3390/s23031365.",
    "mousavix": "S. Mousavi, F. Afghah, and U. R. Acharya, “Inter- and intra-patient ECG heartbeat classification for arrhythmia detection: A sequence to sequence deep learning approach,” arXiv:1812.07421v2, 2019.",
    "zhoutf": "F. Zhou and J. Wang, “Heartbeat classification method combining multi-branch convolutional neural networks and transformer,” iScience, vol. 27, no. 3, art. no. 109307, 2024, doi: 10.1016/j.isci.2024.109307.",
}

# ---------------------------------------------------------------- abstract
unnumbered("Abstract")
P("Automated classification of heartbeats from the electrocardiogram (ECG) supports the screening of long Holter recordings, "
  "but published models often look accurate only because the same patients appear in training and test data. We first "
  "approached the task with a compact one-dimensional convolutional network (1D-CNN) on the raw beat and its RR intervals. It "
  "reached a macro-F1 of 0.505 on unseen MIT-BIH patients, and its input study showed that RR timing and patient-relative inputs "
  "matter most. This progress report then describes the implementation and evaluation of the model proposed in our synopsis: a "
  "Transformer-free, two-branch network in which Mamba blocks encode the raw beat and a bidirectional Vision Mamba encodes an "
  "Adaptive Superlet scalogram, followed by cross-modal Mamba fusion and a classifier over the five AAMI EC57 classes (N, S, V, F, Q).")
P("The model was trained on the MIT-BIH Arrhythmia Database with the inter-patient DS1/DS2 split and tested on unseen MIT-BIH "
  "patients (DS2) and on the St Petersburg INCART database as an out-of-distribution set. With per-modality pooling, an "
  "exponential moving average of the weights and a patient-relative input channel, the final model reaches a macro-F1 (N, S, V, F) "
  "of 0.604 ± 0.002 on DS2 and 0.617 ± 0.018 on INCART over three random seeds, with 224,757 parameters.")
P("Normal (N) and ventricular (V) beats are recognised well, while supraventricular (S) and fusion (F) beats remain the main "
  "weakness. An error analysis traces most of these errors to a few test patients whose rhythms are rare in the training data. "
  "Mamba layers were faster than self-attention only for sequences longer than about 2,000 tokens. PTB-XL could not be used for "
  "beat-level testing because it has no beat annotations. The remaining work is component ablations of the final model, a "
  "patient-adaptive evaluation, a record-level PTB-XL evaluation and stronger statistical testing.")
P("**Keywords:** ECG, arrhythmia classification, Mamba, state-space models, convolutional neural network, superlet transform, inter-patient evaluation.")

# ================================================================ Chapter 1
chapter(1, "Introduction")
H2("1.1 Background")
P("Cardiac arrhythmias are disturbances of the heart's rhythm. Many are harmless, but some, such as frequent ventricular ectopic "
  "beats, are linked to serious heart disease and need follow-up. Long ambulatory (Holter) recordings capture tens of thousands of "
  "beats per day, which is far more than a clinician can read beat by beat, so automatic beat classification is a long-standing "
  "research problem. The MIT-BIH Arrhythmia Database {moody}, distributed through PhysioNet {physionet}, has been the standard "
  "benchmark for this task for decades. The ANSI/AAMI EC57 standard {aami} groups the many beat annotations into five classes: "
  "normal and bundle-branch-block beats (N), supraventricular ectopic beats (S), ventricular ectopic beats (V), fusion beats (F) "
  "and unclassifiable or paced beats (Q).")
P("A recurring problem in this literature is the evaluation protocol. When beats are split randomly into training and test sets, "
  "beats from the same patient appear on both sides and models report accuracies close to 99%. De Chazal et al. {dechazal} "
  "proposed an inter-patient split of MIT-BIH into two record sets, DS1 for training and DS2 for testing, so that test patients "
  "are never seen during training. Under this protocol performance on S and F beats drops sharply, which is a more honest "
  "estimate of how a model would behave on a new patient.")
H2("1.2 Motivation")
P("Most recent deep-learning ECG models are convolutional networks or Transformers {vaswani}. Self-attention in a Transformer "
  "scales quadratically with sequence length. Selective state-space models such as Mamba {mamba} process a sequence in linear "
  "time and have become a credible alternative. In parallel, time–frequency representations of the beat, usually continuous "
  "wavelet scalograms, are widely used as a second input view. The Superlet transform {superlet} combines several wavelets to "
  "improve resolution in both time and frequency, which may help with short transient events such as an early or wide QRS complex.")
P("Our synopsis proposed combining these ideas: Mamba blocks for the raw beat, a bidirectional Vision Mamba for the Superlet "
  "scalogram, and Mamba layers that fuse both. The motivation for this progress report is to implement this design and evaluate "
  "it under the strict inter-patient protocol. Before implementing it, we built a simpler 1D-CNN to set up the pipeline and to "
  "learn which inputs matter on unseen patients (Sections 4.1 and 5.1).")
H2("1.3 Scope of Work")
bullets(["A first approach with a compact 1D-CNN, including a study of input representations and of INCART recordings as "
         "additional training data.",
         "Implementation of the complete pipeline: data loading and segmentation, AAMI mapping, Superlet scalograms, the two-branch "
         "Mamba model, training and evaluation.",
         "Evaluation on MIT-BIH DS2 (unseen patients) and on the INCART database (different hospital, recording equipment and "
         "sampling rate), with three random seeds.",
         "Error analysis at the level of individual test records, and an efficiency comparison of Mamba and Transformer layers."])
H2("1.4 Organisation of the Report")
P("Chapter 2 reviews related work. Chapter 3 states the problem, the objectives and the evaluation metrics. Chapter 4 describes "
  "the first approach (a 1D-CNN) and then the data pipeline, the model, the training procedure and the experimental protocol of "
  "the Mamba model. Chapter 5 presents and discusses the results of both. Chapter 6 lists the remaining work, and Chapter 7 "
  "concludes the report.")

# ================================================================ Chapter 2
chapter(2, "Literature Review")
H2("2.1 Heartbeat Classification and the Inter-Patient Protocol")
P("De Chazal et al. {dechazal} classified heartbeats with linear discriminants on morphology and heartbeat-interval (RR) "
  "features, and introduced the DS1/DS2 inter-patient split that most later work follows. Their results showed that RR-interval "
  "features carry much of the information needed for S beats, because an S beat is defined mainly by its early timing rather "
  "than its shape. Mousavi et al. {mousavix} used a convolutional encoder with a sequence-to-sequence recurrent decoder that "
  "labels a sequence of consecutive beats, and reported results under both intra-patient and inter-patient protocols. Their work "
  "is the closest prior example of using neighbouring beats as context.")
P("Deep learning moved feature extraction into the model. One-dimensional convolutional networks have been applied to the raw "
  "beat in patient-specific {kiranyaz} and in general {acharya} settings, and such a network was our first approach (Section 4.1).")
H2("2.2 Transformers and State-Space Models")
P("The Transformer {vaswani} relates every token to every other token through self-attention, at a cost that grows with the "
  "square of the sequence length. Mamba {mamba} is a selective state-space model: a recurrent state is updated at every step, "
  "and the update parameters depend on the input, so the model can choose what to remember. Its cost grows linearly with "
  "length. Mamba-2 {mamba2} restricts the state transition to a scalar per head. This structured state-space duality (SSD) form "
  "can be computed with chunked matrix multiplications, which run efficiently on GPUs without custom kernels.")
H2("2.3 Vision Mamba")
P("Vision Mamba (Vim) {vim} applies Mamba to images by cutting an image into patches and scanning the patch sequence in both "
  "directions, so that each patch can use context from both sides without self-attention. In our model the 'image' is the "
  "time–frequency scalogram of a beat.")
H2("2.4 Time–Frequency Representations")
P("The continuous wavelet transform (CWT) {cwt} gives a time–frequency map of a signal, but a single wavelet must trade time "
  "resolution against frequency resolution. Moca et al. {superlet} proposed superlets: sets of wavelets with an increasing "
  "number of cycles, combined by a geometric mean. In the adaptive form, the number of wavelets (the order) grows with "
  "frequency. The authors reported sharper time–frequency localisation than single wavelets on synthetic and neural signals; "
  "to our knowledge, its benefit over a CWT for ECG beat classification under the inter-patient protocol has not been measured.")
H2("2.5 Class Imbalance")
P("Normal beats make up about 89% of DS2, and F and Q beats are rare. Focal loss {focal} down-weights examples the model already "
  "classifies confidently, so that training concentrates on hard and rare examples. The synopsis specified focal loss for this reason.")
H2("2.6 Datasets")
P("The MIT-BIH Arrhythmia Database {moody} contains 48 half-hour two-lead recordings from 47 subjects, sampled at 360 Hz, with "
  "every beat annotated by cardiologists. The St Petersburg INCART database {incart} contains 75 half-hour 12-lead recordings "
  "sampled at 257 Hz with beat annotations; it comes from a different hospital and recording system, so it is a useful "
  "out-of-distribution test. PTB-XL {ptbxl} contains about 21,800 ten-second 12-lead recordings, but it is labelled with "
  "diagnostic statements per recording, not per beat.")
H2("2.7 Research Gap")
P("The synopsis claimed three advantages for the proposed design: lower computational cost than Transformers, better features "
  "from the Superlet transform and cross-modal fusion, and accurate beat classification. Each of these is a testable claim. "
  "The gap this project addresses is whether these claims hold under the inter-patient protocol, with multiple seeds and "
  "out-of-distribution testing, rather than on a random beat split. Table 2.1 summarises the works this project builds on.")
table("Table 2.1 Summary of related work used in this project",
      ["Work", "Main idea", "Use in this project"],
      [["de Chazal et al. {dechazal}", "Morphology + RR features; DS1/DS2 inter-patient split", "Evaluation protocol; RR features"],
       ["Kiranyaz et al. {kiranyaz}, Acharya et al. {acharya}", "1D-CNN on the raw beat", "First approach (Section 4.1)"],
       ["Mousavi et al. {mousavix}", "Sequence-to-sequence labelling of consecutive beats", "Related work on beat context"],
       ["Mamba {mamba}, Mamba-2 {mamba2}", "Selective state-space models; SSD chunked form", "Sequence mixer in every block"],
       ["Vision Mamba {vim}", "Bidirectional Mamba over image patches", "2D branch"],
       ["Superlets {superlet}", "Super-resolution time–frequency analysis", "2D input"],
       ["Focal loss {focal}", "Loss that focuses on hard examples", "Training objective"]],
      [1.6, 2.4, 2.0])

# ================================================================ Chapter 3
chapter(3, "Problem Statement & Objectives")
H2("3.1 Problem Statement")
P("Given a single-lead ECG recording with known R-peak locations, assign each heartbeat to one of the five AAMI EC57 classes, "
  "for patients whose recordings were never used in training. The model must be accurate on the minority classes (S, V, F), not "
  "only on normal beats, and it should be built without Transformer self-attention, using Mamba blocks on a raw-signal view and "
  "a Superlet time–frequency view of the beat.")
H2("3.2 Objectives")
bullets(["To design and implement a Transformer-free, two-stage multimodal ECG beat classification pipeline (completed).",
         "To develop a 1D branch using Mamba blocks on the raw beat (completed).",
         "To develop a 2D branch using the Adaptive Superlet Transform and a bidirectional Vision Mamba (completed).",
         "To train on MIT-BIH and classify beats into the five AAMI EC57 classes (completed, inter-patient protocol).",
         "To test and evaluate the model on INCART and PTB-XL (INCART completed; PTB-XL revised, see Section 3.4).",
         "Added during the project: to report every result over three random seeds and to analyse errors per test record."])
H2("3.3 Evaluation Metrics")
P("For each class *c*, with true positives *TP*, false positives *FP* and false negatives *FN* counted one class against the "
  "rest, we report sensitivity (recall), positive predictive value (precision) and the F1 score:", keep=True)
equation("*Se* = *TP* / (*TP* + *FN*)", "3.1")
equation("+*P* = *TP* / (*TP* + *FP*)", "3.2")
equation("*F1* = 2 · *Se* · (+*P*) / (*Se* + (+*P*))", "3.3")
P("The headline metric is the macro-F1 over the four clinically relevant classes, which gives each class equal weight:", keep=True)
equation("Macro-F1 = ¼ · ( *F1*(N) + *F1*(S) + *F1*(V) + *F1*(F) )", "3.4")
P("Q is excluded from the average because DS2 contains only 7 Q beats and INCART only 6. Overall accuracy is reported but not "
  "used for decisions: since about 89% of DS2 beats are normal, a model that predicts N for every beat would already reach 89% accuracy.")
H2("3.4 Revision of the PTB-XL Objective")
P("PTB-XL {ptbxl} provides one set of diagnostic labels per ten-second recording and no beat-level annotations, so it cannot be "
  "scored on the AAMI beat classes. Reporting beat-level results on PTB-XL would therefore require inventing labels. We keep "
  "PTB-XL in the plan as a record-level evaluation (Chapter 6), to be agreed with the project guide.")

# ================================================================ Chapter 4
chapter(4, "Methodology")
P("The work was carried out in two phases. We first built a compact one-dimensional convolutional network (1D-CNN) on the beat "
  "waveform and its RR intervals, to set up the data pipeline and the inter-patient evaluation and to find out which inputs help "
  "on unseen patients (Section 4.1). We then implemented the Mamba model proposed in our synopsis, which is the main model of "
  "this project; Sections 4.2 to 4.7 describe it.")
H2("4.1 First Approach: Compact 1D-CNN")
P("One-dimensional convolutional networks on the raw beat are an established method for heartbeat classification {kiranyaz}, "
  "{acharya}. They are small and quick to train, which made it practical to compare many input representations under identical "
  "conditions before building the larger Mamba model.")
H3("4.1.1 Pre-processing and Inputs")
P("In this phase, baseline wander was removed with 200 ms and 600 ms median filters {dechazal}, power-line interference with a "
  "60 Hz notch filter, and the remaining noise with wavelet denoising (Daubechies-6 wavelet, universal threshold {donoho}, hard "
  "thresholding). Each beat was described by the following inputs:")
bullets(["**Beat waveform.** A 250-sample window of lead MLII, from 250 ms before to 444 ms after the R peak.",
         "**RR features.** The previous and next RR intervals, the mean of the previous ten intervals, and three ratios between them.",
         "**Amplitude-scaled beat.** The beat divided by the patient's typical amplitude, taken as the median peak-to-peak value of "
         "the previous 50 beats.",
         "**Beat minus template.** The beat minus the patient's typical recent beat, taken as the sample-wise median of the "
         "previous 20 beats (Fig. 4.1)."])
P("All patient-relative quantities use past beats only, so these inputs could be computed on a live recording. A second lead "
  "(V1) and a longer 1.6 s window were also tested.")
figure(FIG / "cnn_template.png", "Fig. 4.1 Patient-relative input of the 1D-CNN: each beat (blue), the median of the same "
       "patient's previous 20 beats (orange) and their difference (green)")
H3("4.1.2 Architecture and Training")
P("The network has four one-dimensional convolution blocks (32 to 128 channels) followed by global average pooling. The RR "
  "features pass through a separate RR branch, which is joined with the pooled features before the classifier. The model has "
  "about 95,000 parameters. Table 4.1 lists the training settings.")
table("Table 4.1 Training settings of the 1D-CNN",
      ["Setting", "Value"],
      [["Optimiser", "AdamW with a one-cycle learning-rate schedule"],
       ["Learning rate", "2 × 10⁻³"],
       ["Batch size / epochs", "256 / 20"],
       ["Precision", "bf16 mixed precision"],
       ["Loss", "Class-weighted loss; weights equal the inverse square root of class frequency, computed on the training "
                "patients only"],
       ["Hardware", "NVIDIA RTX 4070 Laptop GPU (8 GB), Windows"]],
      [2.0, 4.0])
H3("4.1.3 Additional Training Data from INCART")
P("To give the network more patients to learn from, the INCART recordings {incart} were converted to the MIT-BIH format. Lead "
  "II, the closest to MLII, was converted to millivolts, resampled from 257 Hz to 360 Hz and cleaned with the same pipeline, and "
  "a one-sample offset between annotation and R peak was corrected. This added 175,696 beats (N 153,519, S 1,958, V 19,994, "
  "F 219). Because the two recording systems differ in amplitude, per-patient amplitude scaling was always applied together "
  "with INCART.")
P("INCART beats were added to the training folds only, so every 1D-CNN score is measured on MIT-BIH patients. In the Mamba "
  "phase INCART was instead held out completely as an out-of-distribution test set (Section 4.6), and no 1D-CNN model was "
  "evaluated on it.")
H3("4.1.4 Evaluation Protocols")
P("Two protocols were used in this phase, both on the 44 non-paced MIT-BIH records split into DS1 and DS2 as in {dechazal}:")
bullets(["**Protocol A (test patients).** Training on DS1 except four validation patients (108, 205, 207 and 223), early "
         "stopping on those patients, and testing on the 22 DS2 patients.",
         "**Protocol B (development).** Five-fold patient-wise cross-validation on DS1, with whole patients in each fold. Every "
         "DS1 beat is predicted once by a model that never saw its patient, the predictions are pooled, and every experiment is "
         "repeated with three random seeds. DS2 is not used."])
P("Results are reported as the macro-F1 over N, S, V and F, with per-class sensitivity and positive predictivity (Section 3.3).")

H2("4.2 Data Pipeline")
H3("4.2.1 Segmentation and Labelling")
P("Recordings are read with the WFDB library. We use the MLII lead of MIT-BIH and lead II of INCART; INCART is resampled from "
  "257 Hz to 360 Hz so that both databases share one sampling rate. Each signal is band-pass filtered between 0.5 Hz and 40 Hz. "
  "Around every annotated R peak we cut a 256-sample window (90 samples before the peak and 166 after, about 0.25 s and 0.46 s). "
  "Beat annotations are mapped to the AAMI classes as in Table 4.2. Figure 4.2 shows one example of each class.")
table("Table 4.2 Mapping of MIT-BIH beat annotations to AAMI EC57 classes",
      ["AAMI class", "Meaning", "MIT-BIH annotation codes"],
      [["N", "Normal and bundle-branch-block beats", "N, L, R, e, j, B, n"],
       ["S", "Supraventricular ectopic beats", "A, a, J, S"],
       ["V", "Ventricular ectopic beats", "V, E, r"],
       ["F", "Fusion of ventricular and normal beats", "F"],
       ["Q", "Paced and unclassifiable beats", "/, f, Q"]],
      [1.0, 2.8, 2.2])
H3("4.2.2 Inter-Patient Split")
P("The four paced records (102, 104, 107 and 217) are excluded, as AAMI recommends. The remaining 44 records follow the DS1/DS2 "
  "split of de Chazal et al. {dechazal}. Four DS1 records that contain S, V and F beats are held out for validation; they choose "
  "the checkpoint and the early-stopping point and are never used for weight updates. Table 4.3 lists the sets.")
table("Table 4.3 Data sets and their use",
      ["Set", "Records", "Beats (N / S / V / F / Q)", "Use"],
      [["Train", "18 DS1 records", "—", "Weight updates"],
       ["Validation", "101, 118, 207, 223", "—", "Checkpoint selection, early stopping"],
       ["MIT-BIH DS2", "22 records", "44,185 / 1,836 / 3,217 / 388 / 7", "Main test set (unseen patients)"],
       ["INCART", "75 records", "153,472 / 1,958 / 19,984 / 219 / 6", "Out-of-distribution test; never used for any decision"]],
      [1.1, 1.4, 2.0, 1.5])
H3("4.2.3 Superlet Scalograms")
P("For the 2D branch, each beat is transformed with the Adaptive Superlet Transform {superlet}. A superlet of order *o* at "
  "frequency *f* combines the responses of *o* Morlet wavelets with *c*₁, 2*c*₁, …, *o·c*₁ cycles through a geometric mean:", keep=True)
equation("*R*_SL(*f*, *t*) = [ ∏ᵢ₌₁…ₒ *R*(*f*, *t*; *i·c*₁) ]^(1/*o*)", "4.1")
P("We use 32 log-spaced frequencies from 2 Hz to 45 Hz, *c*₁ = 3 cycles, and an adaptive order rising from 1 at the lowest "
  "frequency to 12 at the highest. The transform is computed on a 1,024-sample context around the R peak to avoid edge "
  "effects, then cropped to the beat window and pooled in time by a factor of 4, giving a 32 × 64 scalogram.")
H3("4.2.4 RR-Interval Features")
P("Four timing features are computed for every beat: the previous RR interval, the next RR interval and the mean of the last "
  "ten RR intervals, each divided by the recording's mean RR interval, and the ratio of the previous to the next interval. "
  "These features were not in the synopsis. We added them because S beats are defined mainly by their early timing {dechazal}, "
  "and because the 1D-CNN phase confirmed their value (Section 5.1).")
figure(FIG / "examples.png", "Fig. 4.2 Example beats of each AAMI class (top) and their Superlet scalograms (bottom)")

H2("4.3 Model Architecture")
P("Figure 4.3 shows the final model. Each beat enters as three inputs, which are encoded separately, mixed by a fusion stack "
  "and pooled per modality before the classifier. All sequence mixing uses Mamba blocks; there is no self-attention anywhere "
  "in the model.")
figure(FIG / "fig_architecture.png", "Fig. 4.3 Architecture of the final model", width=5.6)
H3("4.3.1 Mamba Block")
P("Every Mamba block in this project uses the Mamba-2 SSD formulation {mamba2}. For an input sequence *x*ₜ, each head keeps a "
  "hidden state *h*ₜ that is updated with an input-dependent scalar decay *a*ₜ and input-dependent projections *B*ₜ and *C*ₜ:", keep=True)
equation("*h*ₜ = *a*ₜ · *h*ₜ₋₁ + *B*ₜ *x*ₜ ,   *y*ₜ = *C*ₜᵀ *h*ₜ", "4.2")
P("A bidirectional block runs this recurrence forwards and backwards and averages the two outputs. We chose SSD over the original "
  "Mamba-1 scan for a practical reason: the official fused CUDA kernels could not be installed reliably on Kaggle or Windows, and "
  "a pure-PyTorch Mamba-1 scan took about 4.6 s for one forward and backward pass of a single layer, which made training "
  "infeasible. SSD keeps the selective, input-dependent recurrence and can be computed with chunked matrix multiplications. "
  "The settings are model width 64, state size 16, convolution width 4, expansion 2, head size 16 and chunk length 64. Each "
  "block is applied as a residual layer with layer normalisation.")
H3("4.3.2 1D Branch: Mamba Encoder")
P("The 256-sample beat is cut into patches of 4 samples, giving 64 tokens, which pass through two Mamba blocks that read the "
  "beat from start to end.")
H3("4.3.3 2D Branch: Vision Mamba")
P("The 32 × 64 scalogram is cut into 8 × 4 patches, giving 4 × 16 = 64 tokens, which pass through two bidirectional Mamba "
  "blocks as in Vim {vim}.")
H3("4.3.4 RR Token, Fusion and Classifier")
P("The four RR features are projected to a single token. The 64 + 64 + 1 = 129 tokens are concatenated and passed through two "
  "bidirectional Mamba blocks, so that tokens from one modality can use information from the other. The classifier averages "
  "the tokens of each modality separately, concatenates the averages, and applies a linear layer and softmax over the five "
  "classes. The model has 224,757 parameters.")

H2("4.4 Training")
P("The loss is the focal loss {focal}. With *pₜ* the predicted probability of the true class and γ = 2:", keep=True)
equation("*L* = −(1 − *pₜ*)^γ · log *pₜ*", "4.3")
P("Training uses AdamW {adamw} with the settings in Table 4.4. After every epoch the model is scored on the validation records, "
  "and the checkpoint with the best validation macro-F1 is kept.")
table("Table 4.4 Training settings",
      ["Setting", "Value"],
      [["Optimiser", "AdamW, learning rate 1 × 10⁻³, weight decay 0.05"],
       ["Schedule", "5% linear warm-up, then cosine decay"],
       ["Batch size / maximum epochs", "128 / 30"],
       ["Early stopping", "Patience 8 epochs on validation macro-F1"],
       ["Regularisation", "Dropout 0.1, stochastic depth 0.05"],
       ["Loss", "Focal loss (γ = 2)"],
       ["Weight averaging", "Exponential moving average, decay 0.998"],
       ["Hardware", "NVIDIA Tesla T4 (Kaggle)"],
       ["Training time", "10 to 17 minutes per seed (mean 12.5)"]],
      [2.2, 3.8])

H2("4.5 Changes Made After the Synopsis")
P("The first implementation followed the synopsis design, apart from the RR token and the SSD blocks. A diagnostic study during "
  "development found that the single RR token was averaged together with 128 signal tokens and was largely ignored. Three "
  "changes were therefore made (Table 4.5). The patient-relative channel follows the 1D-CNN finding of Section 5.1.2, but uses "
  "the median over the whole recording instead of past beats only.")
table("Table 4.5 Changes from the synopsis design",
      ["Change", "What it does", "Reason"],
      [["Per-modality pooling", "Averages the tokens of each modality separately before the classifier",
        "Keeps the RR token from being diluted by 128 signal tokens"],
       ["EMA weights", "Evaluates and saves an exponential moving average of the weights (Eq. 4.4)",
        "Reduces the noise of checkpoint selection on only four validation records"],
       ["Patient-relative channel", "Adds the input minus the median beat (and median scalogram) of the same recording (Eq. 4.5)",
        "Shows the model how a beat differs from this patient's usual beat"]],
      [1.4, 2.5, 2.1])
equation("θ̄ ← β · θ̄ + (1 − β) · θ ,   β = 0.998", "4.4")
equation("*x̃* = *x* − median( *x* over all beats of the recording )", "4.5")
P("The patient-relative channel and the mean-RR normalisation both use every beat of a recording, without labels. The model "
  "is therefore suited to offline (Holter-style) analysis of a complete recording, not to real-time alarms.")

H2("4.6 Experimental Protocol")
P("DS2 is the test set, so choosing among many variants by their DS2 score would itself overfit the test set. To limit this, "
  "we followed three rules:")
bullets(["Every result is the mean ± standard deviation over three random seeds (0, 1, 2), with all other settings fixed.",
         "Design choices were checked on the four validation records.",
         "INCART was never used to choose anything."], style="List Number")
H2("4.7 Tools and Environment")
table("Table 4.6 Software and hardware",
      ["Item", "Details"],
      [["Language and libraries", "Python, PyTorch, NumPy, SciPy, pandas, scikit-learn, WFDB, Matplotlib"],
       ["Package management", "uv (locked environment)"],
       ["Compute", "Mamba model: Kaggle notebooks, NVIDIA Tesla T4 GPU (16 GB); 1D-CNN: NVIDIA RTX 4070 Laptop GPU (8 GB)"],
       ["Code", "One Jupyter notebook with switches for each experiment; per-run results, predictions and checkpoints saved to disk"],
       ["Reproducibility", "Fixed seeds; every run's results, test-set predictions and checkpoints are stored with the code"]],
      [1.8, 4.2])
P("The implementation, the experiment scripts and a first draft of this report were prepared with the help of an AI coding "
  "assistant (Claude, Anthropic). All experiments were run by the team, and their recorded outputs are stored with the code.")

# ================================================================ Chapter 5
chapter(5, "Result and Discussion")
P("Section 5.1 reports the first approach, the 1D-CNN. Sections 5.2 to 5.6 report the Mamba model, the main model of the project.")
H2("5.1 First Approach: 1D-CNN Results")
H3("5.1.1 Baseline on the Test Patients (Protocol A)")
P("Table 5.1 shows three 1D-CNN variants trained on DS1 and tested on the unseen DS2 patients, and Figure 5.1 their confusion matrices.")
table("Table 5.1 1D-CNN trained on DS1 and tested on DS2 (Protocol A; macro-F1 as a fraction, other values in %; mean ± std over 3 seeds)",
      ["Variant", "Macro-F1", "Acc.", "S Se", "S +P", "V Se", "V +P", "F Se", "F +P"],
      [["Beat", "0.411 ± 0.025", "87.1 ± 0.9", "2.3 ± 1.3", "4.5 ± 3.5", "84.6 ± 3.1", "53.5 ± 9.1", "4.4 ± 2.7", "3.1 ± 2.7"],
       ["Beat + class weights", "0.472 ± 0.067", "83.6 ± 5.9", "31.4 ± 9.1", "23.7 ± 18.2", "81.0 ± 9.1", "59.6 ± 14.6", "14.4 ± 6.3", "3.8 ± 1.9"],
       ["Beat + RR + class weights", "0.505 ± 0.022", "74.8 ± 7.6", "40.1 ± 4.7", "21.3 ± 2.7", "89.7 ± 4.3", "82.5 ± 12.0", "48.4 ± 12.0", "2.5 ± 0.6"]],
      [0.95, 0.85, 0.6, 0.6, 0.6, 0.6, 0.6, 0.6, 0.6], size=8)
figure(FIG / "cnn_cm_ds2.png", "Fig. 5.1 DS2 confusion matrices of the three 1D-CNN variants (seed 0; rows are true classes)")
P("Without class weighting the network almost never predicts S and finds only 2.3% of S beats. Class weighting and the RR "
  "features raise S sensitivity to 40% and F sensitivity to 48%, but at the cost of many false alarms: in seed 0, 11,933 normal "
  "DS2 beats are labelled F, so accuracy falls to 74.8% while macro-F1 rises to 0.505. The four validation patients also "
  "over-estimated test performance (macro-F1 0.613 on validation against 0.505 on DS2). For this reason the input study below "
  "used five-fold patient-wise cross-validation instead of a fixed validation set.")
H3("5.1.2 Input Study (Protocol B)")
P("Table 5.2 changes the input of the 1D-CNN one step at a time under DS1 cross-validation, and Figure 5.2 compares the "
  "confusion matrices of the baseline and the best single model.")
table("Table 5.2 Input study with the 1D-CNN (Protocol B: DS1 patient-wise cross-validation, pooled over all 50,969 N, S, V and F beats; 3 seeds)",
      ["1D-CNN input", "Macro-F1", "Acc. (%)", "S Se / +P (%)", "V Se / +P (%)", "F Se / +P (%)"],
      [["Beat (baseline)", "0.517 ± 0.013", "88.8", "32 / 32", "87 / 57", "26 / 8"],
       ["+ second lead (V1)", "0.458 ± 0.013", "85.2", "29 / 17", "87 / 53", "10 / 2"],
       ["1.6 s window", "0.498 ± 0.013", "87.6", "36 / 19", "89 / 53", "28 / 10"],
       ["Amplitude-scaled beat", "0.542 ± 0.010", "89.4", "38 / 19", "91 / 57", "31 / 23"],
       ["+ beat minus template", "0.556 ± 0.017", "93.2", "31 / 25", "86 / 73", "16 / 26"],
       ["Template + amplitude", "0.548 ± 0.008", "92.9", "38 / 26", "87 / 70", "13 / 16"],
       ["Amplitude + INCART", "0.576 ± 0.002", "91.0", "39 / 35", "95 / 61", "46 / 16"],
       ["Template + amplitude + INCART", "0.638 ± 0.010", "93.2", "42 / 48", "91 / 61", "33 / 52"],
       ["Ensemble of the two INCART models", "0.660", "93.3", "41 / 50", "94 / 61", "40 / 63"]],
      [1.81, 1.04, 0.62, 0.84, 0.84, 0.85], size=10)
figure(FIG / "cnn_cm_cv.png", "Fig. 5.2 Confusion matrices over all DS1 beats in cross-validation (mean of 3 seeds): baseline "
       "1D-CNN (left) and template + amplitude + INCART (right)", width=5.6)
P("Three findings stand out:")
bullets(["**Patient-relative inputs help.** Scaling each beat by the patient's typical amplitude and subtracting the patient's "
         "typical recent beat each raised macro-F1, mainly by reducing false V and F alarms.",
         "**INCART helps most together with the template.** Adding INCART raised the template model from 0.548 to 0.638, about "
         "nine times the spread across seeds, but the amplitude-only model by only 0.03. Comparing each beat with the patient's "
         "own normal beat appears to be what lets data from another device and population transfer.",
         "**A second lead and a longer window hurt.** The shape of lead V1 varies strongly between patients, and the model "
         "overfitted to it."])
P("In every configuration about a quarter of the S beats were labelled V and about a third N. The gains were also uneven across "
  "patients: S sensitivity in record 209 rose from 27% to 53%, while in record 118 it fell from 17% to 3%. F results depend "
  "almost entirely on record 208, which holds 372 of the 414 F beats in DS1, and are therefore less reliable.")
H3("5.1.3 Lessons Carried into the Mamba Model")
P("The 1D-CNN phase gave three lessons that shaped the rest of the project:")
bullets(["**RR timing is essential for S beats.** RR features were kept as a separate input, the RR token, in the Mamba model "
         "(Sections 4.2.4 and 4.3.4).",
         "**Patient-relative inputs give the largest gain.** A related patient-relative channel was later added to the Mamba model "
         "(Section 4.5).",
         "**A few validation patients are a poor guide to test performance.** The Mamba model is therefore reported over three "
         "seeds, and cross-validated model selection is planned (Chapter 6)."])
P("The 1D-CNN also had clear limits. Its best result on the unseen DS2 patients was a macro-F1 of 0.505, with many normal beats "
  "flagged as abnormal, and S beats remained hard to find in every configuration. The stronger patient-relative and INCART "
  "variants were scored only in cross-validation on DS1, so their figures cannot be compared with the DS2 results of the Mamba "
  "model. We therefore moved to the model proposed in our synopsis, a multimodal Mamba network that adds a time–frequency view "
  "of the beat, and evaluated it on the DS2 patients and on INCART as an unseen database. On the same DS2 patients the final "
  "Mamba model reaches 0.604 (Section 5.2), against 0.505 for the best 1D-CNN tested there, although the two phases used "
  "different pre-processing and validation patients.")

H2("5.2 Performance of the Final Model")
P("The final model reaches a macro-F1 of 0.604 ± 0.002 on MIT-BIH DS2 and 0.617 ± 0.018 on INCART. Table 5.3 gives the "
  "per-class results, Table 5.4 the result of each seed, and Figure 5.3 the DS2 confusion matrix of seed 0.")
table("Table 5.3 Per-class results of the final model (mean ± std over 3 seeds)",
      ["Class", "DS2 Se", "DS2 +P", "DS2 F1", "INCART F1"],
      [["N", "0.974 ± 0.005", "0.964 ± 0.000", "0.969 ± 0.002", "0.984 ± 0.004"],
       ["S", "0.303 ± 0.019", "0.397 ± 0.058", "0.342 ± 0.025", "0.516 ± 0.036"],
       ["V", "0.893 ± 0.046", "0.867 ± 0.013", "0.880 ± 0.029", "0.917 ± 0.017"],
       ["F", "0.204 ± 0.096", "0.299 ± 0.054", "0.227 ± 0.052", "0.051 ± 0.016"],
       ["Macro-F1 (N, S, V, F)", "", "", "0.604 ± 0.002", "0.617 ± 0.018"],
       ["Accuracy", "", "", "93.8 ± 0.7%", "—"]],
      [1.6, 1.1, 1.1, 1.1, 1.1], first_bold=True)
table("Table 5.4 Macro-F1 of each training seed",
      ["Seed", "MIT-BIH DS2", "INCART", "Validation", "Training time (min)"],
      [["0", "0.606", "0.620", "0.653", "10.4"],
       ["1", "0.604", "0.632", "0.638", "16.7"],
       ["2", "0.603", "0.598", "0.628", "10.4"],
       ["Mean ± std", "0.604 ± 0.002", "0.617 ± 0.018", "0.640 ± 0.013", "12.5"]],
      [1.2, 1.2, 1.2, 1.2, 1.2], first_bold=True)
figure(FIG / "fig_confusion.png", "Fig. 5.3 Confusion matrix of the final model on MIT-BIH DS2 (seed 0; counts and row fractions)", width=3.8)
P("N and V beats are recognised well on both test sets. S beats are the main weakness on DS2: in seed 0, 59% of them are "
  "labelled N. On INCART the model finds 85% of S beats (sensitivity 0.851 ± 0.019), but only 37% of its S predictions are "
  "correct. F beats, which combine normal and ventricular activation, are mostly labelled N (76% in seed 0). The DS2 "
  "macro-F1 varies very little between seeds (± 0.002), while INCART varies more (± 0.018).")

H2("5.3 Comparison with Published Methods")
P("Table 5.5 compares the final model with published deep-learning methods that train on DS1 and test on DS2. Every value was "
  "taken from the table of the original paper. Most papers report only N, S and V, so the comparison uses S and V sensitivity "
  "(Se) and positive predictivity (+P); a macro-F1 over N, S, V and F is given only where all four classes were scored.")
table("Table 5.5 Published inter-patient results on MIT-BIH DS2 (values in %)",
      ["Method", "Model", "S Se", "S +P", "V Se", "V +P", "Macro-F1"],
      [["Wang et al. {wangcwt}", "CWT scalogram + 2D CNN + RR", "74.6", "89.5", "95.7", "93.3", "68.8"],
       ["Zhang et al. {zhangadv}", "Adversarial 1D CNN + RR", "78.8", "90.8", "92.5", "94.3", "—"],
       ["Farag {farag} (a)", "Matched-filter 1D CNN + RR", "81.6", "82.7", "95.0", "95.6", "—"],
       ["Mousavi et al. {mousavix} (b)", "CNN + bidirectional RNN over beat sequences", "88.9", "92.6", "99.9", "99.5", "—"],
       ["Zhou and Wang {zhoutf} (c)", "Multi-branch CNN + Transformer + RR", "81.5", "94.9", "97.6", "98.0", "—"],
       ["Zhou and Wang {zhoutf} (c)", "Transformer branch only", "71.1", "71.9", "94.4", "92.7", "—"],
       ["Our first approach (Section 5.1)", "1D CNN + RR", "40.1", "21.3", "89.7", "82.5", "50.5"],
       ["This work", "Mamba + Vision Mamba + RR token", "30.3", "39.7", "89.3", "86.7", "60.4"]],
      [1.3, 1.62, 0.5, 0.5, 0.5, 0.5, 0.68], size=8)
P("Notes: (a) model MF6, the best of more than 100 variants, all evaluated on DS2; three classes. (b) values from Table III of "
  "the arXiv version; three classes, with SMOTE oversampling of DS1. (c) the first five minutes of every DS2 record were added "
  "to the training set, so the test patients were partly seen. Published values are single reported results; ours are means "
  "over three seeds.", size=9)
bullets(["**The final model is clearly below published inter-patient results on S beats.** The published deep models find "
         "71% to 89% of S beats with a positive predictivity of 72% to 95%; our model finds 30% at 40%. V beats are also "
         "detected somewhat less well (Se 89% against 92.5% to 99.9%).",
         "**Protocol differences explain only part of the gap.** Some rows are optimistic: Zhou and Wang trained on part of "
         "each test patient, Farag chose the best of many variants on DS2, and Mousavi et al. scored three classes. However, "
         "Wang et al. and Zhang et al. use a strict DS1/DS2 protocol and still reach S sensitivity of 75% to 79%.",
         "**The only directly comparable macro-F1 is higher.** Wang et al., whose CWT-scalogram CNN is the closest published "
         "design to our 2D branch, score all four classes and reach 68.8% against our 60.4%, although their F sensitivity is "
         "almost zero (0.26%).",
         "**RR timing is the likely cause.** Zhang et al. report that adding two RR-ratio features raised S sensitivity from "
         "6.3% to 78.8%. Our model has an RR token, yet it finds fewer S beats than a classifier on RR features alone (Se 0.44, "
         "Section 5.4), which suggests it does not use the rhythm information well.",
         "**Mamba against Transformer is not settled by this table.** The Transformer-only branch of Zhou and Wang finds 71% of "
         "S beats, but under a protocol that saw part of each test patient. A fair comparison needs a Transformer encoder "
         "trained in our own pipeline."])

H2("5.4 Error Analysis")
P("Most S and F errors on DS2 come from five recordings (Table 5.6).")
table("Table 5.6 Records responsible for most DS2 errors",
      ["Record(s)", "Finding (seed 0)", "Seeds 0 / 1 / 2"],
      [["232", "Holds 1,381 of DS2's 1,836 S beats; 27% are labelled S and 71% N", "27% / 24% / 20% labelled S"],
       ["202, 219, 222 (atrial fibrillation or flutter)", "820 of 946 false S predictions: in an irregular rhythm every beat looks early",
        "820 of 946 / 545 of 638 / 835 of 1,007 false S"],
       ["213", "Holds 362 of DS2's 388 F beats; 19% are labelled F", "19% / 12% / 31% labelled F"]],
      [1.6, 2.6, 1.8])
bullets(["**DS2 results for S and F describe very few patients.** S performance is mostly about record 232 and F performance about "
         "record 213, so they should not be read as general S or F performance.",
         "**Irregular rhythms produce most false S alarms.** In all three seeds, 82% to 87% of the false S predictions come from "
         "the three atrial fibrillation or flutter records.",
         "**Hand-made rhythm features overfit.** A gradient-boosted classifier on the four RR features alone reached a DS2 macro-F1 "
         "of 0.416 with S sensitivity 0.44. Adding hand-made rhythm-irregularity features reduced S sensitivity to 0.08."])
P("Our interpretation, which these experiments do not prove, is that the remaining errors come mainly from the training data: "
  "DS1 contains few patients whose rhythm resembles record 232 or atrial fibrillation with ectopic beats, so a model trained on "
  "DS1 alone has little to learn from.")

H2("5.5 Computational Efficiency")
P("Table 5.7 and Figure 5.4 compare one bidirectional Mamba (SSD) layer with one Transformer encoder layer of the same width, "
  "both in plain PyTorch on a T4 GPU, for a batch of 8 sequences.")
table("Table 5.7 Time and memory of one layer (batch of 8, T4 GPU)",
      ["Length L", "Mamba time (ms)", "Transformer time (ms)", "Mamba memory (MiB)", "Transformer memory (MiB)"],
      [["128", "5.1", "0.4", "60", "51"], ["512", "5.0", "0.8", "92", "57"],
       ["2,048", "9.7", "11.2", "218", "79"], ["8,192", "41.9", "130.7", "720", "162"]],
      [1.0, 1.25, 1.25, 1.25, 1.25])
figure(FIG / "fig_efficiency.png", "Fig. 5.4 Time and peak memory of one Mamba and one Transformer layer against sequence length")
P("At the length used per beat (129 tokens) the Transformer layer is about 12 times faster, because attention over short "
  "sequences is cheap and highly optimised. Mamba becomes faster only from about 2,000 tokens and is 3.1 times faster at 8,192 "
  "tokens, while using 4.4 times more memory in our implementation. The synopsis claim of lower overhead therefore holds only "
  "for long inputs, such as whole recordings, and not for single beats. The Mamba layer here does not use the fused CUDA "
  "kernels, which would likely reduce both its time and its memory.")

H2("5.6 Status Against the Expected Outcomes of the Synopsis")
table("Table 5.8 Expected outcomes and current status",
      ["Expected outcome (synopsis)", "Status", "Evidence"],
      [["A fully functional end-to-end multimodal classification system", "Achieved",
        "Complete pipeline from raw recordings to beat labels; all runs recorded"],
       ["Lower computational overhead than Transformer models", "Partly",
        "Only for sequences longer than about 2,000 tokens (Section 5.5)"],
       ["Better features from the Superlet transform and cross-modal fusion", "Not yet tested",
        "Requires ablations of the final model (Chapter 6)"],
       ["High-accuracy beat-by-beat AAMI predictions", "Partly",
        "Accuracy 93.8%, macro-F1 0.60; N and V good, S and F weak, and below published inter-patient methods on S (Sections 5.2, 5.3)"]],
      [2.4, 0.9, 2.7])
P("A limitation applies to all Mamba results: DS2 was also used to evaluate development versions of the model, so its scores "
  "may be slightly optimistic. INCART was never used for any decision, and three seeds without a significance test cannot "
  "resolve small differences.")

# ================================================================ Chapter 6
chapter(6, "Future Work Plan")
P("The model is frozen; the remaining work targets evaluation, in the order below.")
table("Table 6.1 Remaining work",
      ["No.", "Task", "Purpose"],
      [["1", "Find why S detection lags published inter-patient methods: check how the RR token is used and compare with "
             "the RR features of the methods in Table 5.5",
        "Addresses the largest gap to published results (Section 5.3)"],
       ["2", "Component ablations of the final model: each branch alone, without the RR token, a plain CWT instead of the "
             "Superlet, and learned fusion against averaging two single-branch models",
        "Tests the synopsis claims about Superlet features and cross-modal fusion"],
       ["3", "Patient-adaptive evaluation: fine-tune on a short labelled stretch at the start of each test recording",
        "Tests whether the main failure (unfamiliar patients) can be fixed with little labelled data; reported separately from inter-patient results"],
       ["4", "PTB-XL record-level evaluation: detect beats, classify them and aggregate to recording labels such as 'contains ventricular ectopic beats'",
        "Fulfils the PTB-XL objective in a valid way; protocol to be agreed with the guide"],
       ["5", "Model selection by cross-validation over DS1 records instead of four fixed validation records",
        "More reliable checkpoint and model selection (Section 5.1)"],
       ["6", "More seeds and paired statistical tests (bootstrap over test records)", "Separate real differences from seed noise"],
       ["7", "Efficiency measurement with the fused Mamba CUDA kernels on long inputs", "Fair test of the efficiency claim"],
       ["8", "Final report and presentation", "Complete documentation of results and limitations"]],
      [0.5, 3.0, 2.5])

# ================================================================ Chapter 7
chapter(7, "Conclusion")
P("We first approached the task with a compact 1D-CNN. On unseen MIT-BIH patients it reached a macro-F1 of 0.505, and its input "
  "study showed that RR timing and patient-relative inputs matter most, raising the cross-validated macro-F1 from 0.517 to 0.638 "
  "with INCART recordings as extra training data. We then implemented the multimodal ECG beat classifier proposed in our "
  "synopsis: a Mamba branch on the raw beat, a bidirectional Vision Mamba branch on Adaptive Superlet scalograms, cross-modal "
  "Mamba fusion and a focal-loss classifier over the five AAMI classes, with per-modality pooling, weight averaging and a "
  "patient-relative input. Under the inter-patient protocol it reaches a macro-F1 of 0.604 ± 0.002 on MIT-BIH DS2 and "
  "0.617 ± 0.018 on INCART with 224,757 parameters, and this configuration is now frozen.")
P("N and V beats are recognised well, but S and F beats remain weak, and most of these errors come from a few test patients "
  "whose rhythms are rare in the training data. On S beats the model is clearly below published inter-patient CNN and "
  "CNN-Transformer methods, which reach S sensitivity of 71% to 89% against our 30%. Mamba is cheaper than attention only for long sequences. The next step is "
  "therefore not a larger model but finding why S detection lags these methods, followed by better evaluation: component ablations of the final model, a patient-adaptive protocol, a "
  "valid record-level use of PTB-XL, and stronger statistical testing.")

# ================================================================ References
unnumbered("References")
missing = [k for k in CITED if k not in REFS]
assert not missing, f"unknown citation keys: {missing}"
unused = [k for k in REFS if k not in CITED]
assert not unused, f"references never cited: {unused}"
for i, key in enumerate(CITED, 1):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.45)
    p.paragraph_format.first_line_indent = Inches(-0.45)
    p.paragraph_format.line_spacing = 1.15
    p.paragraph_format.space_after = Pt(6)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.add_run(f"[{i}]\t{REFS[key]}")
    p.paragraph_format.tab_stops.add_tab_stop(Inches(0.45))

doc.save(OUT)
print("wrote", OUT, "| references:", len(CITED))
