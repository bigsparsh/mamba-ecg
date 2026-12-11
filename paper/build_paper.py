"""Builds the IEEE conference paper (A4) on the official IEEE Word template's styles.
Run from the project root:
    .venv/Scripts/python.exe paper/make_paper_figures.py
    uv run --no-project --with python-docx python paper/build_paper.py
The template (paper/template/conference-template-a4-transitional.docx) is the IEEE A4 conference template,
re-saved by Word as a standard .docx. Headings, table titles, figure captions and references are numbered by its styles.
"""
import re
from copy import deepcopy
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt

ROOT = Path(__file__).resolve().parents[1]
TPL = ROOT / "paper" / "template" / "conference-template-a4-transitional.docx"
FIG = ROOT / "paper" / "figures"
OUT = ROOT / "paper" / "IEEE_paper_multimodal_mamba_ecg.docx"
COL_W = 3.38  # inches, one column of the two-column body

doc = Document(TPL)
body = doc.element.body
sect_paras = [p for p in body.findall(qn("w:p"))
              if p.find(qn("w:pPr")) is not None and p.find(qn("w:pPr")).find(qn("w:sectPr")) is not None]
SECT = [deepcopy(p.find(qn("w:pPr")).find(qn("w:sectPr"))) for p in sect_paras]  # title, authors x2, body
final_sect = body.find(qn("w:sectPr"))
for child in list(body):
    if child is not final_sect:
        body.remove(child)

# ---------------------------------------------------------------- citations (numbered by first appearance)
REFS = {
    "moody": "G. B. Moody and R. G. Mark, “The impact of the MIT-BIH Arrhythmia Database,” IEEE Eng. Med. Biol. Mag., vol. 20, no. 3, pp. 45–50, May 2001.",
    "physionet": "A. L. Goldberger et al., “PhysioBank, PhysioToolkit, and PhysioNet: Components of a new research resource for complex physiologic signals,” Circulation, vol. 101, no. 23, pp. e215–e220, 2000.",
    "aami": "Testing and Reporting Performance Results of Cardiac Rhythm and ST Segment Measurement Algorithms, ANSI/AAMI EC57:2012, Association for the Advancement of Medical Instrumentation, 2012.",
    "dechazal": "P. de Chazal, M. O'Dwyer, and R. B. Reilly, “Automatic classification of heartbeats using ECG morphology and heartbeat interval features,” IEEE Trans. Biomed. Eng., vol. 51, no. 7, pp. 1196–1206, Jul. 2004.",
    "vaswani": "A. Vaswani et al., “Attention is all you need,” in Proc. Adv. Neural Inf. Process. Syst. (NeurIPS), vol. 30, 2017, pp. 5998–6008.",
    "mamba": "A. Gu and T. Dao, “Mamba: Linear-time sequence modeling with selective state spaces,” arXiv:2312.00752, 2023.",
    "superlet": "V. V. Moca, H. Bârzan, A. Nagy-Dăbâcan, and R. C. Mureșan, “Time-frequency super-resolution with superlets,” Nature Commun., vol. 12, art. no. 337, 2021.",
    "mamba2": "T. Dao and A. Gu, “Transformers are SSMs: Generalized models and efficient algorithms through structured state space duality,” in Proc. 41st Int. Conf. Mach. Learn. (ICML), PMLR vol. 235, 2024, pp. 10041–10071.",
    "vim": "L. Zhu, B. Liao, Q. Zhang, X. Wang, W. Liu, and X. Wang, “Vision Mamba: Efficient visual representation learning with bidirectional state space model,” in Proc. 41st Int. Conf. Mach. Learn. (ICML), PMLR vol. 235, 2024, pp. 62429–62442.",
    "cwt": "C. Torrence and G. P. Compo, “A practical guide to wavelet analysis,” Bull. Amer. Meteorol. Soc., vol. 79, no. 1, pp. 61–78, 1998.",
    "incart": "St Petersburg INCART 12-lead Arrhythmia Database, PhysioNet. [Online]. Available: https://physionet.org/content/incartdb/1.0.0/",
    "ptbxl": "P. Wagner et al., “PTB-XL, a large publicly available electrocardiography dataset,” Sci. Data, vol. 7, art. no. 154, 2020.",
    "focal": "T.-Y. Lin, P. Goyal, R. Girshick, K. He, and P. Dollár, “Focal loss for dense object detection,” in Proc. IEEE Int. Conf. Comput. Vis. (ICCV), 2017, pp. 2980–2988.",
    "mousavix": "S. Mousavi, F. Afghah, and U. R. Acharya, “Inter- and intra-patient ECG heartbeat classification for arrhythmia detection: A sequence to sequence deep learning approach,” arXiv:1812.07421v2, 2019.",
    "wangcwt": "T. Wang, C. Lu, Y. Sun, M. Yang, C. Liu, and C. Ou, “Automatic ECG classification using continuous wavelet transform and convolutional neural network,” Entropy, vol. 23, no. 1, art. no. 119, 2021.",
    "zhangadv": "J. Zhang, A. Liu, D. Liang, X. Chen, and M. Gao, “Interpatient ECG heartbeat classification with an adversarial convolutional neural network,” J. Healthc. Eng., vol. 2021, art. no. 9946596, 2021.",
    "farag": "M. M. Farag, “A tiny matched filter-based CNN for inter-patient ECG classification and arrhythmia detection at the edge,” Sensors, vol. 23, no. 3, art. no. 1365, 2023.",
    "zhoutf": "F. Zhou and J. Wang, “Heartbeat classification method combining multi-branch convolutional neural networks and transformer,” iScience, vol. 27, no. 3, art. no. 109307, 2024.",
    "adamw": "I. Loshchilov and F. Hutter, “Decoupled weight decay regularization,” in Proc. Int. Conf. Learn. Represent. (ICLR), 2019.",
}
ORDER = []


def cite(text):
    def num(k):
        if k not in REFS:
            raise KeyError(k)
        if k not in ORDER:
            ORDER.append(k)
        return ORDER.index(k) + 1

    def group(m):
        keys = re.findall(r"\{(\w+)\}", m.group(0))
        return ", ".join(f"[{num(k)}]" for k in keys)
    return re.sub(r"(?:\{\w+\})+", group, text)


# ---------------------------------------------------------------- helpers
def add_runs(p, text, italic_all=False):
    for part in re.split(r"(\*\*.+?\*\*|\*[^*]+?\*)", cite(text)):
        if not part:
            continue
        if part.startswith("**"):
            r = p.add_run(part[2:-2]); r.bold = True
        elif part.startswith("*"):
            r = p.add_run(part[1:-1]); r.italic = True
        else:
            r = p.add_run(part)
            if italic_all:
                r.italic = True
    return p


def para(text, style="Body Text", align=None):
    p = doc.add_paragraph(style=style)
    add_runs(p, text)
    if align is not None:
        p.alignment = align
    return p


def end_section(sp, cols=None):
    p = doc.add_paragraph()
    s = deepcopy(sp)
    if cols:
        c = s.find(qn("w:cols")); c.set(qn("w:num"), str(cols))
    p._p.get_or_add_pPr().append(s)


def H1(t): doc.add_paragraph(t, style="Heading 1")
def H2(t): doc.add_paragraph(t, style="Heading 2")
def H5(t): doc.add_paragraph(t, style="Heading 5")


def bullets(items):
    for it in items:
        para(it, style="bullet list")


def math_runs(p, text):
    for part in re.split(r"(_\{[^}]*\}|\^\{[^}]*\}|\*[^*]+?\*)", text):
        if not part:
            continue
        if part[0] in "_^":
            inner = part[2:-1]
            for sub in re.split(r"(\*[^*]+?\*)", inner):
                if not sub:
                    continue
                r = p.add_run(sub.strip("*")); r.italic = sub.startswith("*")
                if part[0] == "_":
                    r.font.subscript = True
                else:
                    r.font.superscript = True
        else:
            r = p.add_run(part[1:-1] if part.startswith("*") else part)
            r.italic = part.startswith("*")


def equation(text, n):
    p = doc.add_paragraph(style="equation")
    pPr = p._p.get_or_add_pPr()
    tabs = OxmlElement("w:tabs")
    for val, pos in (("clear", 2520), ("clear", 5040), ("center", int(COL_W / 2 * 1440)), ("right", int(COL_W * 1440) - 10)):
        t = OxmlElement("w:tab"); t.set(qn("w:val"), val); t.set(qn("w:pos"), str(pos)); tabs.append(t)
    pPr.append(tabs)
    p.add_run("\t")
    math_runs(p, text)
    p.add_run(f"\t({n})")
    for r in p.runs:
        r.font.name = "Times New Roman"
        rf = r._r.get_or_add_rPr().find(qn("w:rFonts"))
        rf.set(qn("w:cs"), "Times New Roman"); rf.set(qn("w:eastAsia"), "Times New Roman")


def figure(path, cap, width=COL_W):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.space_before = Pt(6)
    p.add_run().add_picture(str(path), width=Inches(width))
    add_runs(doc.add_paragraph(style="figure caption"), cap)


def borders(tbl):
    tblPr = tbl._tbl.tblPr
    b = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{edge}"); e.set(qn("w:val"), "single"); e.set(qn("w:sz"), "4"); e.set(qn("w:color"), "000000")
        b.append(e)
    tblPr.append(b)


NUMERIC = re.compile(r"[\d.,±%/ —+−()-]*")


def table(cap, header, rows, widths):
    t_head = doc.add_paragraph(style="table head")
    add_runs(t_head, cap)
    t_head.paragraph_format.keep_with_next = True
    t = doc.add_table(rows=1 + len(rows), cols=len(header))
    borders(t)
    t.alignment = 1
    for i, row in enumerate([header] + rows):
        for j, val in enumerate(row):
            c = t.cell(i, j); c.width = Inches(widths[j])
            p = c.paragraphs[0]
            p.style = doc.styles["table col head" if i == 0 else "table copy"]
            add_runs(p, str(val))
            centre = i == 0 or (j > 0 and NUMERIC.fullmatch(str(val).replace("**", "")))
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if centre else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.keep_with_next = i < len(rows)
    sp = doc.add_paragraph(style="Body Text"); sp.paragraph_format.space_after = Pt(0)
    sp.paragraph_format.line_spacing = Pt(4)


# ================================================================ title and authors
doc.add_paragraph("Evaluating a Multimodal Mamba Model for Inter-Patient ECG Heartbeat Classification", style="paper title")
end_section(SECT[0])
AUTHORS = ["Manish Kumar Gupta", "Sparsh Singh", "Aditya Nandan", "Mohammad Shahnawaz Khan"]


def author(name, right):
    p = doc.add_paragraph(style="Author")
    if right:
        p.add_run().add_break(WD_BREAK.COLUMN)
    lines = [(name, False), ("Dept. of Computer Science & Engineering", True), ("Graphic Era Deemed to be University", True),
             ("Dehradun, India", False), ("email address or ORCID", False)]
    for k, (text, it) in enumerate(lines):
        r = p.add_run(text); r.italic = it
        if k < len(lines) - 1:
            r.add_break()


author(AUTHORS[0], False); author(AUTHORS[1], True)
end_section(SECT[1], cols=2)
author(AUTHORS[2], False); author(AUTHORS[3], True)
end_section(SECT[2], cols=2)

# ================================================================ abstract and keywords
p = doc.add_paragraph(style="Abstract")
r = p.add_run("Abstract"); r.italic = True
p.add_run("—Heartbeat classifiers are often evaluated with random beat-level splits, which place the same patients in training "
          "and test data and overstate accuracy. We implement a Transformer-free multimodal model in which Mamba blocks encode "
          "the raw beat, a bidirectional Vision Mamba encodes an adaptive superlet scalogram, and bidirectional Mamba blocks fuse "
          "both views together with an RR-interval token. Each modality is pooled separately, the weights are averaged with an "
          "exponential moving average, and every input is paired with a patient-relative channel. Under the inter-patient "
          "protocol on MIT-BIH, and on the St Petersburg INCART database as an out-of-distribution test, the model reaches a "
          "macro-F1 over the N, S, V and F classes of 0.604 ± 0.002 on MIT-BIH DS2 and 0.617 ± 0.018 on INCART over three "
          "seeds, with 224,757 parameters. Normal and ventricular beats are recognised well, while supraventricular and fusion "
          "beats remain weak; a record-level error analysis shows that most of these errors come from five test records, and "
          "the S-beat sensitivity (30%) is far below that of published inter-patient CNN and CNN–Transformer methods. Mamba "
          "was faster than self-attention only beyond about 2,000 tokens.")
p = doc.add_paragraph(style="Keywords")
r = p.add_run("Keywords"); r.italic = True
p.add_run("—electrocardiogram, arrhythmia, heartbeat classification, Mamba, state-space model, superlet transform, "
          "inter-patient evaluation")

# ================================================================ I. Introduction
H1("Introduction")
para("Ambulatory (Holter) electrocardiogram (ECG) recordings contain tens of thousands of beats per day, so automatic beat "
     "classification has been studied for decades, mostly on the MIT-BIH Arrhythmia Database {moody}{physionet}. The ANSI/AAMI "
     "EC57 standard {aami} groups beat annotations into five classes: normal and bundle-branch-block beats (N), supraventricular "
     "ectopic beats (S), ventricular ectopic beats (V), fusion beats (F) and paced or unclassifiable beats (Q).")
para("How a model is evaluated largely decides the numbers it reports. When beats are split randomly, beats of the same patient "
     "appear in both training and test sets, and accuracies close to 99% are common. De Chazal et al. {dechazal} proposed an "
     "inter-patient split of MIT-BIH into record sets DS1 (training) and DS2 (testing); under this protocol S and F beats become "
     "much harder, because the model must generalise to patients it has never seen.")
para("Recent ECG models increasingly use Transformers {vaswani}, whose self-attention cost grows quadratically with sequence "
     "length. Selective state-space models such as Mamba {mamba} scale linearly, and superlets {superlet} promise sharper "
     "time–frequency maps than single wavelets. Our project proposal combined these ideas in one Transformer-free model. "
     "This paper reports how it performs under inter-patient evaluation. Our contributions are:")
bullets(["An implementation of a multimodal model with a Mamba branch on the raw beat, a Vision Mamba branch on superlet "
         "scalograms and Mamba fusion, evaluated on MIT-BIH DS2 and on INCART with three seeds.",
         "Per-class results and a record-level error analysis showing that DS2 scores for S and F beats describe very few patients.",
         "A comparison with published inter-patient CNN and CNN–Transformer results on DS2.",
         "A measurement of when a Mamba layer is cheaper than a Transformer layer."])

# ================================================================ II. Related work
H1("Related Work")
H2("Inter-Patient Heartbeat Classification")
para("De Chazal et al. {dechazal} combined morphology and RR-interval features in linear discriminants and showed that RR "
     "features carry much of the information about S beats, which are defined by their early timing. Mousavi et al. {mousavix} "
     "labelled sequences of consecutive beats with a convolutional encoder and a recurrent sequence-to-sequence decoder. Later "
     "inter-patient methods combine RR features with convolutional networks on the beat {zhangadv}{farag}, on its CWT scalogram "
     "{wangcwt}, or with a Transformer branch {zhoutf}; Section V-B compares them with our model.")
H2("State-Space Models")
para("Mamba {mamba} updates a recurrent state with input-dependent parameters, so its cost grows linearly with length. Mamba-2 "
     "{mamba2} restricts the state transition to a scalar per head; this state-space duality (SSD) form can be computed with "
     "chunked matrix products. Vision Mamba {vim} scans image patches in both directions to replace self-attention in vision models.")
H2("Time–Frequency Inputs")
para("The continuous wavelet transform (CWT) {cwt} trades time resolution against frequency resolution. Superlets {superlet} "
     "combine wavelets with increasing numbers of cycles through a geometric mean to improve both.")

# ================================================================ III. Method
H1("Method")
H2("Data")
para("MIT-BIH contains 48 half-hour two-lead recordings from 47 subjects at 360 Hz {moody}. We use lead MLII, exclude the paced "
     "records 102, 104, 107 and 217, and follow the DS1/DS2 split {dechazal}. Four DS1 records (101, 118, 207, 223) are held out "
     "for checkpoint selection, leaving 18 training records. INCART {incart} contains 75 half-hour 12-lead recordings at 257 Hz "
     "from a different hospital; we use lead II resampled to 360 Hz and never use INCART for any decision. Signals are band-pass "
     "filtered (0.5–40 Hz) and a 256-sample window (0.25 s before and 0.46 s after the R peak) is cut around each annotated beat. "
     "Annotations are mapped to the AAMI classes as in EC57 {aami}. PTB-XL {ptbxl} was not used because it has diagnostic labels "
     "per 10-s recording, not per beat.")
H2("Inputs")
para("Each beat has three inputs. The first is the raw 256-sample window. The second is an adaptive superlet scalogram {superlet} "
     "with 32 log-spaced frequencies from 2 to 45 Hz. At frequency *f*, a superlet of order *o* is the geometric mean of the "
     "responses *R* of Morlet wavelets with *c*₁, 2*c*₁, …, *o·c*₁ cycles:")
equation("*R*_{SL}(*f*, *t*) = [ ∏_{*i*=1…*o*} *R*(*f*, *t*; *i c*_{1}) ]^{1/*o*}", 1)
para("with *c*₁ = 3 and *o* rising from 1 to 12 with frequency. It is computed on a 1,024-sample context, cropped to the beat "
     "and pooled to 32 × 64. The third input is four RR features: previous, next and mean of the last ten RR intervals, each "
     "divided by the recording's mean RR, and the previous-to-next ratio.")
H2("Architecture")
para("Fig. 1 shows the model. All sequence mixing uses Mamba-2 SSD blocks {mamba2}; for input *x*ₜ each head updates")
equation("*h*_{*t*} = *a*_{*t*} *h*_{*t*−1} + *B*_{*t*} *x*_{*t*} ,   *y*_{*t*} = *C*_{*t*}^{T} *h*_{*t*}", 2)
para("where the scalar decay *a*ₜ and the projections *B*ₜ and *C*ₜ depend on the input. A bidirectional block averages a "
     "forward and a backward pass. We use SSD rather than the original Mamba scan because the fused CUDA kernels could not be "
     "installed on our platforms, and a pure-PyTorch Mamba-1 scan took about 4.6 s per forward and backward pass of one layer. "
     "The 1D branch cuts the beat into 64 patches of 4 samples and applies two Mamba blocks. The 2D branch cuts the scalogram "
     "into 64 patches of 8 × 4 and applies two bidirectional blocks {vim}. The RR features form one token. The 129 tokens are "
     "concatenated and mixed by two bidirectional blocks, then averaged per modality, concatenated and classified by a linear "
     "layer. The model width is 64 and the state size 16, for 224,757 parameters in total.")
figure(FIG / "fig_architecture.png", "Model architecture. “rel.” marks the patient-relative channel (Section III-D).")
H2("Design Choices")
para("Three choices go beyond a plain two-branch design. (i) Each modality is pooled separately, so that the single RR token is "
     "not diluted by 128 signal tokens. (ii) An exponential moving average (EMA) of the weights with decay 0.998 is evaluated "
     "and saved, to reduce the noise of checkpoint selection on four validation records. (iii) Each input is paired with a "
     "patient-relative channel,")
equation("*x̃* = *x* − median(*x* over all beats of the recording),", 3)
para("which shows the model how a beat differs from that patient's usual beat. Like the mean-RR normalisation, it uses the whole "
     "recording without labels, so the model suits offline Holter analysis rather than real-time alarms.")
H2("Training")
para("The loss is the focal loss {focal},")
equation("*L* = −(1 − *p*_{*t*})^{γ} log *p*_{*t*} ,", 4)
para("where *p*ₜ is the predicted probability of the true class and γ = 2. We use AdamW {adamw} (learning rate 10⁻³, "
     "weight decay 0.05), 5% warm-up and cosine decay, batch size 128, up to 30 epochs and early stopping with patience 8 on "
     "validation macro-F1. One run takes 10–17 min on an NVIDIA T4 GPU.")

# ================================================================ IV. Protocol
H1("Evaluation Protocol")
para("For each class we compute sensitivity *Se*, positive predictive value +*P* and *F1* = 2 *Se* (+*P*) / (*Se* + (+*P*)). "
     "The headline metric is")
equation("Macro-F1 = ¼ Σ_{*c* ∈ (N, S, V, F)} *F*1_{*c*} .", 5)
para("Q is excluded because DS2 contains only 7 Q beats and INCART 6. Accuracy is not used for decisions: N beats are 89% of DS2, "
     "so predicting N for every beat already gives 89%. The model is trained with seeds 0, 1 and 2, and we report the mean ± "
     "standard deviation. Design choices were checked on the validation records, and INCART was never used for any decision.")

# ================================================================ V. Results
H1("Results")
H2("Overall and Per-Class Performance")
para("The model reaches a macro-F1 of 0.604 ± 0.002 on DS2 (seeds: 0.606, 0.604, 0.603) and 0.617 ± 0.018 on INCART (0.620, "
     "0.632, 0.598), with a DS2 accuracy of 93.8 ± 0.7%. Table I gives per-class results and Fig. 2 the DS2 confusion matrix of "
     "seed 0. N and V beats are recognised well on both sets. On DS2, 59% of S beats are labelled N, and most F beats (76%) are "
     "labelled N. On INCART the model finds 85% of S beats, but only 37% of its S predictions are correct.")
table("Per-Class Results of the Final Model (Mean Over 3 Seeds; F1 as Mean ± Std)", ["Class", "DS2 Se", "DS2 +P", "DS2 F1", "INCART F1"],
      [["N", "0.974", "0.964", "0.969 ± 0.002", "0.984 ± 0.004"],
       ["S", "0.303", "0.397", "0.342 ± 0.025", "0.516 ± 0.036"],
       ["V", "0.893", "0.867", "0.880 ± 0.029", "0.917 ± 0.017"],
       ["F", "0.204", "0.299", "0.227 ± 0.052", "0.051 ± 0.016"],
       ["Macro", "", "", "0.604 ± 0.002", "0.617 ± 0.018"]], [0.52, 0.5, 0.5, 0.93, 0.93])
figure(FIG / "fig_confusion.png", "Confusion matrix of the final model on MIT-BIH DS2 (seed 0): counts and row fractions.", width=2.6)
H2("Comparison with Published Methods")
para("Table II lists published deep-learning results that train on DS1 and test on DS2, copied from the original papers. Most "
     "report only N, S and V, so we compare S and V sensitivity and +P; macro-F1 over N, S, V and F is shown only where all four "
     "classes were scored. Some protocols are more favourable than ours: Mousavi et al. {mousavix} scored three classes with "
     "SMOTE oversampling, Farag {farag} chose the best of over 100 variants on DS2, and Zhou and Wang {zhoutf} added the first "
     "five minutes of every DS2 record to training. Yet Wang et al. {wangcwt} and Zhang et al. {zhangadv}, with strict DS1/DS2 "
     "protocols, still find 75–79% of S beats against our 30%. Wang et al., whose CWT-scalogram CNN is closest to our 2D "
     "branch, also reach a higher macro-F1 (68.8% against 60.4%) despite almost no correct F beats. Zhang et al. report that "
     "two RR-ratio features raised their S sensitivity from 6.3% to 78.8%; our model, which has an RR token, finds fewer S "
     "beats than a classifier on RR features alone (Section V-C), so it appears not to use rhythm information well. The "
     "Transformer-only branch of Zhou and Wang finds 71% of S beats, but under a protocol that saw part of each test patient, "
     "so this table does not show whether Mamba is better or worse than a Transformer encoder.")
table("Published Inter-Patient Results on MIT-BIH DS2 (%; MF1 = Macro-F1 Over N, S, V, F)", ["Method", "S Se", "S +P", "V Se", "V +P", "MF1"],
      [["CWT + 2D CNN {wangcwt}", "74.6", "89.5", "95.7", "93.3", "68.8"],
       ["Adversarial CNN {zhangadv}", "78.8", "90.8", "92.5", "94.3", "—"],
       ["Matched-filter CNN {farag}", "81.6", "82.7", "95.0", "95.6", "—"],
       ["CNN + seq2seq RNN {mousavix}", "88.9", "92.6", "99.9", "99.5", "—"],
       ["CNN + Transformer {zhoutf}", "81.5", "94.9", "97.6", "98.0", "—"],
       ["Transformer only {zhoutf}", "71.1", "71.9", "94.4", "92.7", "—"],
       ["**Ours (Mamba)**", "30.3", "39.7", "89.3", "86.7", "60.4"]], [1.3, 0.38, 0.42, 0.38, 0.42, 0.42])
H2("Error Analysis")
para("Most DS2 errors on S and F beats come from five records (Table III). Record 232 contains 75% of all DS2 S beats, and record "
     "213 contains 93% of the F beats, so DS2 S and F scores mostly describe two patients. In all three seeds, 82–87% of the "
     "false S predictions come from three records with atrial fibrillation or flutter, where an irregular rhythm makes every "
     "beat look early. A gradient-boosted classifier on the four RR features alone reached a DS2 macro-F1 of 0.416 with S "
     "sensitivity 0.44, and adding hand-made rhythm-irregularity features reduced S sensitivity to 0.08, a sign of overfitting "
     "to DS1 patients.")
table("DS2 Records with Most Errors (Seed 0)", ["Record", "Finding"],
      [["232", "1,381 of 1,836 S beats; 27% labelled S, 71% N"],
       ["202, 219, 222", "Atrial fibrillation or flutter; 820 of 946 false S predictions"],
       ["213", "362 of 388 F beats; 19% labelled F"]], [0.85, 2.53])
H2("Efficiency")
para("Fig. 3 compares one bidirectional Mamba layer with one Transformer encoder layer of the same width in plain PyTorch on a "
     "T4 GPU. At the 129 tokens used per beat, the Transformer layer is about 12 times faster (0.41 against 5.1 ms per batch of "
     "8). Mamba becomes faster only around 2,000 tokens and is 3.1 times faster at 8,192 tokens, while using 4.4 times more "
     "memory (720 against 162 MiB) without fused kernels. The efficiency advantage therefore applies to long inputs such as "
     "whole recordings, not to single beats.")
figure(FIG / "fig_efficiency.png", "Time per batch of 8 sequences for one bidirectional Mamba (SSD) layer and one Transformer encoder layer.")

# ================================================================ VI. Discussion
H1("Discussion and Limitations")
para("The model is stable across seeds on DS2 (± 0.002) and keeps its macro-F1 on INCART, a database from a different hospital "
     "and recording system, but it does not reach published inter-patient results on S beats. Its remaining errors are concentrated in a few patients whose rhythms are rare in DS1, which agrees "
     "with the long-standing finding that inter-patient variation limits this benchmark {dechazal}.")
para("The study has limitations. DS2 was also used to evaluate development versions of the model, so its numbers may be slightly "
     "optimistic; INCART was never used for decisions. Three seeds without a significance test cannot resolve small differences. "
     "We report the complete model only: ablations that isolate the contribution of the superlet input and of learned fusion "
     "are future work. Model selection relied on four validation records, the patient-relative channel needs the whole "
     "recording, only one lead was used, and Mamba ran without fused kernels. The published results in Table II come from other "
     "pipelines and mostly single runs; a fair test of the encoder would retrain CNN and Transformer baselines in our pipeline.")

# ================================================================ VII. Conclusion
H1("Conclusion")
para("A Transformer-free multimodal Mamba model with 224,757 parameters reached a macro-F1 of 0.604 ± 0.002 on unseen MIT-BIH "
     "patients and 0.617 ± 0.018 on INCART. N and V beats are recognised well, S and F beats remain weak, and most remaining "
     "errors come from a few patients with rhythms that are rare in the training data. Its S-beat detection is well below published "
     "inter-patient CNN and CNN–Transformer methods. Mamba was cheaper than attention only "
     "for long sequences. Future work will first find why S detection lags, then run component ablations, evaluate patient-adaptive fine-tuning and a record-level "
     "use of PTB-XL, and use cross-validated model selection with paired statistical tests.")

H5("Acknowledgment")
para("The authors thank Mr. Yogesh Lohumi, Department of Computer Science & Engineering, Graphic Era Deemed to be University, for "
     "guidance. Parts of the code and of the manuscript text were drafted with the help of an AI assistant (Claude, Anthropic); "
     "the authors ran all experiments and reviewed all content.")

H5("References")
for k in ORDER:
    doc.add_paragraph(REFS[k], style="references")
unused = [k for k in REFS if k not in ORDER]
assert not unused, f"references never cited: {unused}"
end_section(SECT[3])

doc.save(OUT)
print("wrote", OUT, "| references:", len(ORDER))
