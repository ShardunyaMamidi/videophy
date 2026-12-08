"""Build the project report as a Word document (python-docx)."""
import csv, re
from docx import Document
from docx.shared import Pt, Inches, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_COLOR_INDEX
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

FIG = "report/figures/"
OUT = "report/Caching_and_Physics_Report.docx"
ACCENT = RGBColor(0x1F, 0x3A, 0x5F)
GREY = RGBColor(0x52, 0x51, 0x4E)

doc = Document()

# ---------- page setup ----------
sec = doc.sections[0]
sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
for side in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
    setattr(sec, side, Inches(1))
sec.different_first_page_header_footer = True

# ---------- styles ----------
st = doc.styles
normal = st["Normal"]
normal.font.name = "Calibri"; normal.font.size = Pt(11)
normal.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
normal.paragraph_format.space_after = Pt(6)
normal.paragraph_format.line_spacing = 1.15

def style_heading(name, size, before, after, color=ACCENT):
    s = st[name]
    s.font.name = "Calibri"; s.font.size = Pt(size); s.font.bold = True; s.font.color.rgb = color
    rpr = s.element.get_or_add_rPr(); rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts"); rpr.append(rf)
    for a in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rf.set(qn(a), "Calibri")
    s.paragraph_format.space_before = Pt(before); s.paragraph_format.space_after = Pt(after)
    s.paragraph_format.keep_with_next = True
style_heading("Heading 1", 16, 18, 8)
style_heading("Heading 2", 13, 12, 4)
style_heading("Heading 3", 11.5, 10, 3)

cap = st.add_style("CaptionText", 1)
cap.base_style = normal
cap.font.size = Pt(9.5); cap.font.color.rgb = GREY
cap.paragraph_format.space_before = Pt(3); cap.paragraph_format.space_after = Pt(12)

# ---------- helpers ----------
def add_runs(p, text, size=None, color=None):
    """Supports **bold**, *italic* and [[placeholder]] (yellow highlight)."""
    for tok in re.split(r"(\*\*.+?\*\*|\[\[.+?\]\]|\*[^*]+?\*)", text):
        if not tok:
            continue
        if tok.startswith("**"):
            r = p.add_run(tok[2:-2]); r.bold = True
        elif tok.startswith("[["):
            r = p.add_run("[" + tok[2:-2] + "]"); r.font.highlight_color = WD_COLOR_INDEX.YELLOW
        elif tok.startswith("*"):
            r = p.add_run(tok[1:-1]); r.italic = True
        else:
            r = p.add_run(tok)
        if size: r.font.size = Pt(size)
        if color: r.font.color.rgb = color
    return p

def P(text, align=None, after=None):
    p = doc.add_paragraph(); add_runs(p, text)
    p.paragraph_format.alignment = align if align is not None else WD_ALIGN_PARAGRAPH.JUSTIFY
    if after is not None: p.paragraph_format.space_after = Pt(after)
    return p

def B(items, style="List Bullet"):
    for t in items:
        p = doc.add_paragraph(style=style); add_runs(p, t)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT

H1 = lambda t: doc.add_heading(t, level=1)
H2 = lambda t: doc.add_heading(t, level=2)
H3 = lambda t: doc.add_heading(t, level=3)

counters = {"Figure": 0, "Table": 0}
def caption(kind, text):
    counters[kind] += 1
    p = doc.add_paragraph(style="CaptionText")
    r = p.add_run(f"{kind} {counters[kind]}. "); r.bold = True
    add_runs(p, text)
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    return counters[kind]

def figure(path, text, width=6.0):
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.keep_with_next = True; p.paragraph_format.space_after = Pt(0)
    p.add_run().add_picture(FIG + path, width=Inches(width))
    caption("Figure", text)

def shade(cell, hex_fill):
    tcPr = cell._tc.get_or_add_tcPr(); shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), hex_fill)
    tcPr.append(shd)

def table(rows, widths, text, size=9.5, header_fill="1F3A5F", align=None):
    """Caption goes above the table."""
    caption("Table", text)
    doc.paragraphs[-1].paragraph_format.keep_with_next = True
    doc.paragraphs[-1].paragraph_format.space_after = Pt(4)
    t = doc.add_table(rows=len(rows), cols=len(rows[0]))
    t.style = "Table Grid"; t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, row in enumerate(rows):
        for j, val in enumerate(row):
            c = t.cell(i, j); c.width = Inches(widths[j])
            p = c.paragraphs[0]; p.paragraph_format.space_after = Pt(1); p.paragraph_format.line_spacing = 1.0
            add_runs(p, str(val), size=size, color=RGBColor(0xFF, 0xFF, 0xFF) if i == 0 else None)
            if i == 0:
                for r in p.runs: r.bold = True
                shade(c, header_fill)
            elif i % 2 == 0:
                shade(c, "F2F4F7")
            if align and j > 0 and i > 0:
                if j in align: p.alignment = align[j]
    # repeat header row on page breaks
    trPr = t.rows[0]._tr.get_or_add_trPr(); h = OxmlElement("w:tblHeader"); h.set(qn("w:val"), "true"); trPr.append(h)
    spacer = doc.add_paragraph(); spacer.paragraph_format.space_after = Pt(6)
    return t

def page_break():
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

def field(paragraph, instr, placeholder=""):
    r = paragraph.add_run(); b = OxmlElement("w:fldChar"); b.set(qn("w:fldCharType"), "begin"); r._r.append(b)
    r = paragraph.add_run(); it = OxmlElement("w:instrText"); it.set(qn("xml:space"), "preserve"); it.text = instr; r._r.append(it)
    r = paragraph.add_run(); s = OxmlElement("w:fldChar"); s.set(qn("w:fldCharType"), "separate"); r._r.append(s)
    paragraph.add_run(placeholder)
    r = paragraph.add_run(); e = OxmlElement("w:fldChar"); e.set(qn("w:fldCharType"), "end"); r._r.append(e)

# footer page numbers (not on the title page)
fp = sec.footer.paragraphs[0]; fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
field(fp, "PAGE", "1")
for r in fp.runs: r.font.size = Pt(9); r.font.color.rgb = GREY

# ---------- data ----------
res = list(csv.DictReader(open("gen_videos_baseline/results.csv", newline="", encoding="utf-8")))
ev = list(csv.DictReader(open("gen_videos_baseline/eval_baseline.csv", newline="", encoding="utf-8")))

# =====================================================================
# TITLE PAGE
# =====================================================================
for _ in range(6):
    doc.add_paragraph()
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("Does Caching Break Physics?"); r.bold = True; r.font.size = Pt(28); r.font.color.rgb = ACCENT
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("Training-Free Feature Caching and Physical Commonsense\nin Video Diffusion Models"); r.font.size = Pt(16); r.font.color.rgb = GREY
p.paragraph_format.space_after = Pt(36)
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("Project Report"); r.font.size = Pt(13); r.bold = True
for line in ["Shardunya Mamidi", "November 2026"]:
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(line); r.font.size = Pt(12)
for _ in range(8):
    doc.add_paragraph()
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
add_runs(p, "Model: Wan2.1 T2V-1.3B   |   Caching: TeaCache, EasyCache   |   Evaluation: VideoPhy-2-AutoEval", size=10, color=GREY)
page_break()

# =====================================================================
# ABSTRACT + CONTENTS
# =====================================================================
p = doc.add_paragraph(); r = p.add_run("Abstract"); r.bold = True; r.font.size = Pt(16); r.font.color.rgb = ACCENT
P("Video diffusion models can now generate convincing short clips from text, but they are slow, because every sampling step runs a large transformer over tens of thousands of video tokens. Training-free feature caching speeds up sampling by reusing intermediate results between neighbouring steps instead of recomputing them. A possible cost is that this reuse damages motion and physical plausibility, which matter most for action-heavy video. This report tests whether two caching methods, TeaCache and EasyCache, change the physical commonsense of videos generated by the Wan2.1 T2V-1.3B model.")
P("We generated one video for each of the first 30 prompts of the VideoPhy-2 benchmark under three settings (no cache, TeaCache and EasyCache), recorded the generation time of every video, and scored all 90 videos with VideoPhy-2-AutoEval. Because of our GPU memory limit, the evaluator was loaded with 8-bit weights. EasyCache gave the lowest median generation time, 478 s against 828 s without caching (1.7 times faster), and was faster than the baseline on 24 of 30 prompts. TeaCache was unexpectedly slower, with a median of 1224 s, and was slower than the baseline on 16 of 30 prompts. The automatic scores did not change with caching: every setting received the same semantic adherence score on every prompt (mean 2.3 out of 5) and a physical commonsense score of 4 on every video.")
P("Within the limits of this evaluation, caching had little to no measurable effect on physical commonsense, and EasyCache produced videos of the same assessed quality in less time. The evaluator, however, gave identical scores to videos that are visibly different and sometimes clearly unphysical. We argue that the 8-bit quantized judge, which we used because of our computational limit, is the most likely reason the scores collapsed to the same values, and we describe how a follow-up study could test the hypothesis more reliably.")
p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(18)
r = p.add_run("Contents"); r.bold = True; r.font.size = Pt(16); r.font.color.rgb = ACCENT
toc = doc.add_paragraph()
field(toc, 'TOC \\o "1-2" \\h \\z \\u', "Right-click and choose Update Field to build the table of contents.")
page_break()

# =====================================================================
# 1 INTRODUCTION
# =====================================================================
H1("1. Introduction")
H2("1.1 Motivation")
P("Text-to-video diffusion models such as Wan2.1, HunyuanVideo and CogVideoX can turn a sentence into a short, realistic clip. Their main practical drawback is speed. Sampling runs the full diffusion transformer (DiT) at every one of tens of denoising steps, and every step processes a large grid of spatio-temporal tokens. Zhou et al. (2025) report that a single 5-second 720p HunyuanVideo clip takes about two GPU hours on an NVIDIA H20. Images are slow too: one 1328×1328 Qwen-Image image takes about 127 seconds (Liu et al., 2025b). In our own experiments, even the smallest Wan2.1 model needed a median of about 14 minutes to generate one 5-second 480p clip.")
P("Many methods try to reduce this cost: better solvers that need fewer steps, distillation into faster students, quantization and pruning, and caching. Caching is attractive because it is training-free and works on existing models without changing their weights. It relies on a simple observation: the features a transformer computes at neighbouring denoising steps are very similar, so much of the work is repeated. Caching stores some of these features and reuses them, skipping whole network evaluations.")
P("Skipping computation is not free, though. The usual way to check a caching method is to compare its output with the uncached output (for example with PSNR, SSIM or LPIPS) or to report general video-quality scores. These measures say whether a video still *looks* right, not whether its motion still obeys physics: whether a ball bounces, whether liquid keeps its volume, whether a falling object accelerates. A cache that reuses features across steps could plausibly smooth, freeze or distort motion in ways that break physics without hurting per-frame appearance much. Physical commonsense is already one of the weakest areas of current video models (Bansal et al., 2026; Motamed et al., 2025), so any further loss would matter.")
H2("1.2 Research question and hypothesis")
P("This project asks one question: **does training-free caching keep generated videos physically plausible, or does the speed-up cost physics?** To answer it we compare two caching methods, TeaCache and EasyCache, against no caching, on the same model, prompts and seed, and we measure both sides of the trade-off: generation time and physical commonsense.")
P("Our hypothesis was that aggressive or motion-unaware caching lowers physical commonsense, and that the effect would be strongest on fast, action-heavy prompts, where the content changes most between steps and frames.")
H2("1.3 Contributions")
B([
    "A controlled comparison of no caching, TeaCache and EasyCache on Wan2.1 T2V-1.3B, using action-centric prompts from the VideoPhy-2 benchmark (90 generated videos).",
    "Generation-time measurements for every video, summarised with medians, spread and paired significance tests.",
    "Semantic adherence (SA) and physical commonsense (PC) scores for all 90 videos from VideoPhy-2-AutoEval, run with 8-bit weights to fit our GPU.",
    "An analysis of why the automatic scores did not separate the settings, supported by fidelity measurements (PSNR and SSIM against the uncached videos) and a frame-by-frame qualitative comparison.",
])
H2("1.4 Structure of the report")
P("Section 2 explains diffusion models, video generation with Wan2.1, the two caching methods and the VideoPhy-2 benchmark. Section 3 reviews related work. Section 4 describes the experimental method, and Section 5 presents the results. Section 6 discusses what the results mean and why the automatic scores behaved as they did. Sections 7 and 8 cover limitations and future work, and Section 9 concludes. The appendices list every prompt and the per-prompt results.")

# =====================================================================
# 2 BACKGROUND
# =====================================================================
H1("2. Background")
H2("2.1 Diffusion models")
P("Diffusion models (Ho et al., 2020) learn to reverse a gradual noising process. During training, Gaussian noise is added to real data over many small steps until nothing but noise is left, and a neural network learns to undo one step at a time, usually by predicting the noise that was added. To generate a new sample, the model starts from pure random noise and applies the learned denoising step repeatedly until a clean sample appears. The starting noise is drawn from a random number generator, so the **random seed** fixes the initial noise and, with it, much of the layout of the final sample.")
P("Many recent models, including Wan2.1, use flow matching (Lipman et al., 2023) instead of the original noise-prediction formulation. The network learns a velocity field that moves samples from noise towards data along nearly straight paths, and sampling means solving an ordinary differential equation with a numerical solver over a fixed number of steps. For the purposes of this report the two views are equivalent: generating one sample costs the number of steps multiplied by the cost of one network evaluation.")
H2("2.2 Diffusion transformers and video generation")
P("Early diffusion models used convolutional U-Nets. The Diffusion Transformer (DiT) of Peebles and Xie (2023) replaced the U-Net with a transformer that operates on patches of the latent image. The current timestep is turned into an embedding that modulates every transformer block through adaptive layer normalisation, which scales and shifts the block's inputs. This detail matters for TeaCache, which uses the timestep-modulated input as a cheap signal of how much the output is about to change.")
P("Video DiTs extend this idea to space and time. A variational autoencoder (VAE) first compresses the video into a smaller latent grid. The grid is cut into patches, each patch becomes a token, and attention lets every token exchange information with others across both space and time. Text conditioning is added through cross-attention to the output of a text encoder.")
P("**Wan2.1** (Wan Team, 2025) is an open family of video generation models. We use its smallest text-to-video model, T2V-1.3B, which generates 832×480 videos of 81 frames at 16 frames per second (about 5 seconds). Wan2.1 uses a 3D causal VAE that compresses video by 4 times in time and 8 times in each spatial direction, a umT5 text encoder, and a flow-matching DiT. For our resolution, the 81 frames become 21 latent frames of 60×104, and with 2×2 patches this gives about 33,000 tokens per video. The 1.3B model needs only about 8 GB of GPU memory, which is why it fits our hardware.")
H2("2.3 Why sampling is expensive")
P("Self-attention cost grows with the square of the number of tokens, so 33,000 tokens make every transformer pass costly. Wan2.1's default sampler uses 50 steps, and classifier-free guidance doubles the work at each step, because the model is evaluated once with the prompt and once without it. A single video therefore needs on the order of a hundred passes through the transformer. This is why generation takes minutes even for a 1.3-billion-parameter model, and hours for larger models at higher resolutions.")
H2("2.4 Ways to accelerate sampling")
P("Acceleration methods fall into four broad groups (Liu et al., 2025b):")
B([
    "**Fewer steps with better solvers.** Samplers such as DDIM (Song et al., 2021) and DPM-Solver (Lu et al., 2022) reach good quality in fewer steps by taking larger, more accurate steps along the sampling trajectory.",
    "**Distillation.** Progressive distillation (Salimans and Ho, 2022) and consistency models (Song et al., 2023) train a student model that needs only a few steps. These methods require extra training, which is expensive for video models.",
    "**Quantization and pruning.** Storing weights in lower precision, for example 8-bit integers (Dettmers et al., 2022), or removing parts of the network reduces memory use and can increase speed, with some risk to quality.",
    "**Caching.** Reusing computation across denoising steps, without any training. This is the focus of this report.",
])
H2("2.5 Feature caching")
P("Caching methods rely on the observation that the outputs of transformer blocks change slowly between adjacent denoising steps, especially in the middle and late part of sampling. Early methods used fixed schedules. DeepCache (Ma et al., 2024) reuses high-level U-Net features across steps. For DiTs, FORA (Selvaraju et al., 2024) reuses attention and MLP outputs at fixed intervals, and Pyramid Attention Broadcast (Zhao et al., 2024) reuses spatial, temporal and cross-attention outputs at different rates. Fixed schedules ignore the fact that the rate of change differs between steps, prompts and models. Newer methods therefore decide at run time when it is safe to reuse. Every caching method has to answer two questions: **when** is reuse safe, and **what** should be reused?")
H3("2.5.1 TeaCache")
P("TeaCache (Liu et al., 2025a) caches the *residual* of the whole transformer, meaning the difference between its output and its input at a step where it was fully computed. At a skipped step, the cached residual is simply added to the new input. To decide when to skip, TeaCache needs an estimate of how much the output would change, but the output is exactly what it wants to avoid computing. It therefore uses a cheap proxy: the timestep-embedding-modulated input of the first transformer block. It computes the relative L1 distance between this proxy at consecutive steps and rescales it with a polynomial fitted offline, so that the rescaled value tracks the real output difference more closely. The rescaled distances are accumulated over skipped steps. When the total exceeds a threshold δ, the model is computed in full and the accumulator is reset. A larger δ skips more steps and runs faster, at the cost of fidelity. The polynomial must be calibrated for each model; the authors provide coefficients for several models, including Wan2.1.")
H3("2.5.2 EasyCache")
P("EasyCache (Zhou et al., 2025) is designed to need no offline calibration. Its authors observe that after the first few steps, the ratio between how much the model's output changes and how much its input changes (the *transformation rate*) stays roughly stable within a run. EasyCache measures this rate whenever it runs the model in full. At later steps it estimates the output change as the transformation rate times the observed input change and accumulates this estimate. While the accumulated change stays below a threshold τ, it reuses the cached transformation vector (output minus input). Once the threshold is passed, it computes the model in full and refreshes the rate. The first few steps, where content changes fastest, are always computed in full. Because the decision is made from quantities observed during the run, the method adapts to each prompt automatically. Its authors report speed-ups of roughly 2 to 3 times on HunyuanVideo and Wan2.1.")
table([
    ["", "TeaCache", "EasyCache"],
    ["What is reused", "Residual of the whole transformer (output minus input)", "Transformation vector of the whole transformer (output minus input)"],
    ["Decision signal", "Relative L1 change of the timestep-modulated input, rescaled by a fitted polynomial", "Input change multiplied by the transformation rate measured at the last full step"],
    ["Calibration", "Offline polynomial fit per model", "None; adapts at run time"],
    ["Main setting", "Accumulated-change threshold δ", "Accumulated-change threshold τ and number of warm-up steps"],
    ["Training needed", "No", "No"],
], [1.3, 2.45, 2.45], "Comparison of the two caching methods used in this study.")
H2("2.6 Evaluating physical commonsense: VideoPhy-2")
P("VideoPhy-2 (Bansal et al., 2026) is an action-centric benchmark for physical commonsense in video generation. It starts from everyday actions, such as a tennis serve, pouring a drink or bending an object, grouped into categories such as *Sports and Physical Activities* and *Object Interactions*. A large language model expands each action into a detailed *upsampled* prompt that is used for generation. A subset of prompts is marked as *hard* because the physics involved is especially demanding. For each generated video, human annotators rated two things on a scale from 1 to 5:")
B([
    "**Semantic adherence (SA):** does the video match the prompt?",
    "**Physical commonsense (PC):** does the video obey real-world physics?",
])
P("The main summary metric is the **joint score**: the share of videos with both SA ≥ 4 and PC ≥ 4. A video only counts as a success if it shows the requested action *and* the action looks physically plausible. The benchmark also lists physical rules a video should follow, such as conservation of mass or momentum, and asks whether each rule is followed or violated.")
P("Human rating does not scale to many experiments, so the authors trained **VideoPhy-2-AutoEval**, a video-language model that predicts SA, PC and rule adherence. It is built on VideoCon-Physics (Bansal et al., 2024a), which in turn is based on the mPLUG-Owl video-language model (Ye et al., 2023). We use VideoPhy-2 because its prompts are action-centric, its hard subset stresses physics, and AutoEval lets every setting be scored by the same judge.")

# =====================================================================
# 3 RELATED WORK
# =====================================================================
H1("3. Related Work")
H2("3.1 Caching methods for diffusion models")
P("Liu et al. (2025b) survey caching methods for diffusion models and sort them along two lines: static methods with fixed reuse schedules, and dynamic methods that decide at run time. Static examples include DeepCache (Ma et al., 2024) for U-Nets, and FORA (Selvaraju et al., 2024), Δ-DiT (Chen et al., 2024) and Pyramid Attention Broadcast (Zhao et al., 2024) for DiTs. Dynamic examples include TeaCache (Liu et al., 2025a) and EasyCache (Zhou et al., 2025). These methods are usually evaluated on speed-up, on similarity to the uncached output (PSNR, SSIM and LPIPS), and on general video-quality benchmarks such as VBench. Physical plausibility is rarely measured directly. This is the gap our project addresses: a method can preserve appearance well and still change motion in a way that breaks physics.")
H2("3.2 Physics in video generation")
P("Several benchmarks show that current video models often fail at physics. VideoPhy (Bansal et al., 2024b) introduced human ratings of physical commonsense for generated videos of material interactions. PhyGenBench (Meng et al., 2024) tests specific physical laws in mechanics, optics, thermodynamics and material properties. Physics-IQ (Motamed et al., 2025) asks models to continue real videos and finds that visual realism does not imply physical understanding. VideoPhy-2 (Bansal et al., 2026) extends this line to action-centric prompts and an automatic evaluator. Tang et al. (2026) study how physical plausibility relates to the initial diffusion noise, which suggests that the random seed alone can change whether a sample obeys physics. This point becomes important in our discussion of seeds (Section 6.6).")
H2("3.3 Automatic evaluation of generated video")
P("Because human rating is slow and expensive, video-language models are increasingly used as automatic judges. VideoCon (Bansal et al., 2024a) trained such a model to check whether a video matches a caption, and VideoPhy-2-AutoEval builds on it for physics. These judges see only a sample of frames at reduced resolution, and they may rely partly on the text of the prompt rather than on the video. Large models are also often quantized to fit on available hardware. LLM.int8() (Dettmers et al., 2022) showed that 8-bit inference can preserve the accuracy of large language models, but its effect on fine-tuned video judges, whose decisions can hinge on small visual details, is much less studied. Our results bear on this question.")

# =====================================================================
# 4 METHODOLOGY
# =====================================================================
H1("4. Methodology")
H2("4.1 Overview")
P("Figure 1 summarises the experiment. We took the first 30 prompts from VideoPhy-2 and generated one video per prompt with Wan2.1 T2V-1.3B under each of three settings: no cache (the baseline), TeaCache and EasyCache. This gave 90 videos, and we recorded the generation time of each. All 90 videos were then scored by VideoPhy-2-AutoEval for semantic adherence and physical commonsense. Finally, we compared generation time with the scores across the three settings.")
figure("fig_pipeline.png", "Experimental pipeline. Only the caching setting changes between the three branches; the model, prompts, resolution and sampling settings are the same.", 6.0)
H2("4.2 Model and generation settings")
P("Table 2 lists the generation settings. Everything except the caching method was kept the same across the three settings, so any difference between them should come from caching.")
table([
    ["Setting", "Value"],
    ["Model", "Wan2.1 T2V-1.3B (text-to-video)"],
    ["Resolution", "832 × 480"],
    ["Frames / frame rate / length", "81 frames at 16 fps (about 5.1 s)"],
    ["Sampling steps", "[[fill in: number of sampling steps]]"],
    ["Guidance scale", "[[fill in: classifier-free guidance scale]]"],
    ["Random seed", "Same seed for all three settings ([[fill in: seed value]])"],
    ["Prompt used for generation", "VideoPhy-2 upsampled caption"],
    ["Settings compared", "No cache (baseline), TeaCache, EasyCache"],
    ["Hardware", "[[fill in: GPU model and memory]]"],
], [2.2, 4.0], "Generation settings, identical for all three settings except for the caching method.")
H2("4.3 Caching configurations")
P("Both caching methods were applied to the same Wan2.1 model, using the public implementations released with each paper. TeaCache was run with an accumulated-change threshold of [[fill in: TeaCache threshold δ]] and the polynomial coefficients provided for Wan2.1. EasyCache was run with a threshold of [[fill in: EasyCache threshold τ]] and [[fill in: number]] warm-up steps. Each method was run with a single configuration; we did not sweep the thresholds.")
H2("4.4 Prompt selection")
P("We used the first 30 prompts of the VideoPhy-2 evaluation set. Each prompt has a short caption (the seed description) and a longer upsampled caption written by a language model; the upsampled caption was used for generation, and the short caption was used when asking the judge about semantic adherence. Table 3 describes the sample. It covers 25 different actions, is dominated by sports, and includes 10 prompts from the hard subset. The full list of prompts is given in Appendix B.")
table([
    ["Property", "Value"],
    ["Number of prompts", "30 (first 30 rows of the VideoPhy-2 evaluation set)"],
    ["Distinct actions", "25 (e.g. archery, backflip, pouring beer, volleyball spiking, yo-yo)"],
    ["Category: Sports and Physical Activities", "25 prompts"],
    ["Category: Object Interactions", "5 prompts"],
    ["Hard subset", "10 prompts (20 regular)"],
    ["Videos per prompt per setting", "1 (90 videos in total)"],
], [2.8, 3.4], "Composition of the prompt sample.")
H2("4.5 Automatic evaluation with VideoPhy-2-AutoEval")
P("Each video was scored twice by VideoPhy-2-AutoEval, once for SA and once for PC, using the official inference script. The script samples 32 frames uniformly from the video and resizes them to 224×224 pixels before passing them to the model. The two questions are asked differently:")
B([
    "**SA:** the model is shown the video and asked whether it matches the short caption, and answers with a score from 1 to 5.",
    "**PC:** the model is shown only the video and asked whether it adheres to the physical laws. The caption is *not* included, so the score depends only on what the model sees.",
])
P("Decoding is greedy, so the same input always gives the same answer, and the text output is parsed into an integer score. The joint score was computed as the share of videos with SA ≥ 4 and PC ≥ 4.")
P("**8-bit quantization.** The evaluator in full precision did not fit in our GPU memory, so we loaded it with 8-bit weights (LLM.int8() through the bitsandbytes library) and 16-bit activations. This roughly halves the memory needed. It is the main computational compromise in this study, and we return to its effect in Section 6.2.")
H2("4.6 Measuring generation time")
P("For every video, the generation script recorded the wall-clock time from the start to the end of generation, in seconds. Videos were generated one at a time on the same machine. Each prompt was generated once per setting, so there is a single timing measurement per video. Because a few runs took far longer than the rest, we report medians and interquartile ranges alongside means, and we test differences between settings with the Wilcoxon signed-rank test, which compares the paired times for the same prompt without assuming a normal distribution.")
H2("4.7 Fidelity relative to the uncached video")
P("As an additional check, not part of the original plan, we measured how much each cached video differs from the uncached video for the same prompt. We computed the peak signal-to-noise ratio (PSNR) over all 81 frames and the structural similarity index (SSIM) on every fourth frame in greyscale. With the same seed and prompt, caching should change details rather than the whole scene, so a cached video should stay close to its uncached counterpart. This measurement therefore tells us both how strongly caching altered the output and whether the three settings really started from the same noise.")

# =====================================================================
# 5 RESULTS
# =====================================================================
H1("5. Results")
H2("5.1 Generation time")
P("Table 4 summarises the generation times. EasyCache had the lowest median time, 478 s, compared with 828 s without caching: a 1.7 times speed-up on the median video. TeaCache had the highest median, 1224 s, which is slower than not caching at all. The means tell a different story, because a few very slow runs pull them up: the baseline mean (1524 s) is higher than both cached means, mainly because of three baseline runs that took between about 4,000 and 8,300 s. For this reason we treat the median as the main summary of speed.")
table([
    ["Statistic", "No cache", "TeaCache", "EasyCache"],
    ["Median time (s)", "828", "1224", "**478**"],
    ["Interquartile range (s)", "801 to 1239", "550 to 1827", "432 to 1568"],
    ["Mean time (s)", "1524", "1279", "1248"],
    ["Standard deviation (s)", "1863", "853", "1473"],
    ["Fastest / slowest run (s)", "755 / 8311", "371 / 3712", "389 / 5300"],
    ["Total time for 30 videos (h)", "12.7", "10.7", "10.4"],
    ["Faster than no cache on", "–", "14 of 30 prompts", "24 of 30 prompts"],
    ["Median speed-up vs no cache", "1.0×", "0.68× (slower)", "1.73×"],
], [2.2, 1.33, 1.33, 1.34], "Generation time per video for each setting (30 videos each).",
   align={1: WD_ALIGN_PARAGRAPH.CENTER, 2: WD_ALIGN_PARAGRAPH.CENTER, 3: WD_ALIGN_PARAGRAPH.CENTER})
figure("fig_median_time.png", "Median generation time per video. Whiskers show the interquartile range (25th to 75th percentile). EasyCache is fastest; TeaCache is slower than no caching.", 4.6)
P("Figure 3 shows the time for every prompt. The baseline is fairly consistent: 20 of its 30 runs took between 755 and 1,000 s, as expected for a model that does the same amount of work for every prompt. The exceptions are a handful of much slower runs, most strikingly prompts 6 and 24. The cached settings vary much more from prompt to prompt, because caching skips a different number of steps for each prompt and because some runs were slowed down for reasons outside the method (Section 6.5).")
figure("fig_per_prompt_time.png", "Generation time for every prompt and setting. Prompt indices match Appendix A.", 6.2)
P("Figure 4 shows the same data as a distribution on a logarithmic scale, which makes the structure clearer. EasyCache's times fall into two groups: 21 runs between 389 and 600 s (median 443 s), and 9 runs between about 1,460 and 5,300 s. TeaCache's times are spread almost evenly between 371 and 3,712 s; its 14 runs under 1,000 s had a median of 481 s. The baseline forms a tight group around 800 s with a tail of slow runs. The fast groups of both cached methods sit well below the baseline group, which suggests that both methods do save time when a run is not slowed down by other factors.")
figure("fig_time_distribution.png", "Distribution of generation times (log scale). Each dot is one video; the black line marks the median.", 4.6)
H2("5.2 Speed-up per prompt")
P("Figure 5 shows the speed-up of each cached method on each prompt, defined as the baseline time divided by the cached time, so values above 1 mean the cached run was faster. EasyCache was faster on 24 of the 30 prompts, with a median per-prompt speed-up of 1.81× and a geometric mean of 1.43×. TeaCache was faster on only 14 prompts, with a median per-prompt speed-up of 0.80× (that is, slower) and a geometric mean of 1.10×.")
figure("fig_speedup.png", "Speed-up of each cached method relative to no cache for every prompt (log scale). Points above the dashed line are faster than no caching.", 6.2)
P("Because single timings are noisy, we tested whether the paired differences are statistically significant with the Wilcoxon signed-rank test. Neither difference reaches the usual 5% level: EasyCache against no cache gives p = 0.080, TeaCache against no cache gives p = 0.45, and TeaCache against EasyCache gives p = 0.16. EasyCache's advantage is clear in the typical run but not statistically significant across all 30 prompts, mainly because of its nine slow runs.")
H2("5.3 AutoEval scores")
P("Table 5 and Figure 6 show the automatic scores. The result is striking: **the three settings received exactly the same scores.** On every one of the 30 prompts, the SA score was the same for the uncached, TeaCache and EasyCache videos, and every one of the 90 videos received a PC score of 4.")
table([
    ["Metric", "No cache", "TeaCache", "EasyCache"],
    ["Mean semantic adherence (SA, 1 to 5)", "2.30", "2.30", "2.30"],
    ["SA distribution (score 2 / 3 / 4)", "23 / 5 / 2", "23 / 5 / 2", "23 / 5 / 2"],
    ["Mean physical commonsense (PC, 1 to 5)", "4.00", "4.00", "4.00"],
    ["PC distribution", "all 30 videos = 4", "all 30 videos = 4", "all 30 videos = 4"],
    ["Joint score (SA ≥ 4 and PC ≥ 4)", "2 of 30 (6.7%)", "2 of 30 (6.7%)", "2 of 30 (6.7%)"],
    ["Prompts with the same SA as no cache", "–", "30 of 30", "30 of 30"],
], [2.5, 1.23, 1.23, 1.24], "VideoPhy-2-AutoEval scores (8-bit evaluator) for each setting.",
   align={1: WD_ALIGN_PARAGRAPH.CENTER, 2: WD_ALIGN_PARAGRAPH.CENTER, 3: WD_ALIGN_PARAGRAPH.CENTER})
figure("fig_sa_distribution.png", "Distribution of semantic adherence scores. The three settings have identical distributions; the per-prompt scores are identical too.", 4.6)
P("The SA scores are low overall. Most videos (23 of 30 in each setting) scored 2, meaning the judge found that they only partly matched their captions, and only two prompts per setting reached SA = 4 (prompt 13, a parasail being inflated, and prompt 24, folded clothes on shelves). As a result, the joint score is 6.7% for all three settings. The PC score of 4 for every video means that, according to the judge, all videos were mostly physically plausible, regardless of setting.")
H2("5.4 Results by prompt subset")
P("Our hypothesis predicted the largest effect of caching on hard, action-heavy prompts. Table 6 splits the results by the hard subset and by category. The scores are identical across settings in every subset, so there is no sign of a larger effect on hard prompts. Hard prompts did get slightly lower SA scores (mean 2.1 against 2.4) and no joint successes, which is consistent with them being harder for the generator. The timing pattern is the same in every subset: EasyCache has the lowest median and TeaCache the highest.")
table([
    ["Subset", "Prompts", "Median time: no cache / TeaCache / EasyCache (s)", "Mean SA (all settings)", "PC (all settings)", "Joint"],
    ["Regular", "20", "860 / 1084 / 490", "2.40", "4.0", "2 of 20"],
    ["Hard", "10", "811 / 1346 / 463", "2.10", "4.0", "0 of 10"],
    ["Sports and Physical Activities", "25", "824 / 1278 / 498", "2.28", "4.0", "2 of 25"],
    ["Object Interactions", "5", "863 / 1170 / 435", "2.40", "4.0", "0 of 5"],
], [1.75, 0.65, 1.85, 0.75, 0.6, 0.6], "Results by subset. Scores were identical for the three settings within every subset.")
H2("5.5 Fidelity relative to the uncached video")
P("Figure 7 and Table 7 show how far each cached video is from the uncached video for the same prompt. Both methods give very low similarity: a mean PSNR of about 9 dB and a mean SSIM of about 0.4. For comparison, caching papers typically report PSNR values above 20 dB when cached and uncached videos are generated from the same seed, because caching changes details while keeping the scene. Values around 9 dB are what one would expect from two unrelated videos of a similar subject. Only one video comes above 15 dB (TeaCache on prompt 9).")
figure("fig_psnr.png", "PSNR of each cached video against the uncached video for the same prompt. The shaded band marks the range typically reported for same-seed caching.", 6.2)
table([
    ["Fidelity vs no cache", "TeaCache", "EasyCache"],
    ["PSNR, mean / median (dB)", "9.45 / 8.90", "9.21 / 8.88"],
    ["PSNR, range (dB)", "6.9 to 18.0", "5.4 to 14.0"],
    ["SSIM, mean", "0.431", "0.410"],
    ["SSIM, range", "0.20 to 0.63", "0.13 to 0.58"],
], [2.6, 1.8, 1.8], "Similarity of cached videos to the uncached videos (30 prompts).",
   align={1: WD_ALIGN_PARAGRAPH.CENTER, 2: WD_ALIGN_PARAGRAPH.CENTER})
P("The qualitative comparison in the next subsection confirms why: the three videos for a prompt differ from the very first frame, in camera angle, background and object appearance. In other words, the three settings did not produce three versions of the same video; they produced three different videos. We discuss the likely cause in Section 6.6.")
H2("5.6 Qualitative comparison")
P("Figures 8 to 10 show four frames (at 0, 1.6, 3.3 and 5 seconds) from the three videos for three prompts. All three prompts received the same SA score in every setting and a PC score of 4 in every setting.")
figure("strip_0000.png", "Prompt 0: “A yo-yo is tossed against a brick wall; it bounces back without sustaining visible damage.” SA = 2 and PC = 4 in all settings.", 6.27)
P("In the yo-yo example (Figure 8), the uncached video shows a large yo-yo whose surface pattern melts and changes between frames. The TeaCache yo-yo hangs from a string and swings in front of a blurred wall, and the EasyCache yo-yo stays pressed against the wall without a clear bounce. None of the three clearly shows the toss and bounce described in the prompt, which fits the low SA score, but the judge rated all three as equally physical.")
figure("strip_0016.png", "Prompt 16: “A volleyball is spiked, hitting the wooden floor of the court and producing a soundless bounce visible by its slight dip and subsequent rebound.” SA = 2 and PC = 4 in all settings.", 6.27)
P("The volleyball example (Figure 9) shows clear physics errors. In the uncached video, the ball appears out of nowhere halfway through the clip. In the TeaCache video, the ball is visible at the start, disappears completely at 1.6 seconds and reappears later, which violates object permanence. In the EasyCache video, the ball appears in mid-air and seems to hover above the floor, with a shadow that does not follow it. All three videos still received PC = 4.")
figure("strip_0019.png", "Prompt 19 (hard subset): “A person runs, then performs a backflip onto a skateboard.” SA = 2 and PC = 4 in all settings.", 6.27)
P("In the backflip example (Figure 10), none of the three videos shows a backflip; the person runs and then rides or steps onto a skateboard. The scenes are completely different between settings, yet the scores are identical. Across these examples, the visible differences between settings, and the visible physics errors within settings, are not reflected in the automatic scores.")

# =====================================================================
# 6 DISCUSSION
# =====================================================================
H1("6. Discussion")
H2("6.1 Does caching affect physical commonsense?")
P("Within this evaluation, the answer is no: TeaCache and EasyCache received exactly the same physical commonsense and semantic adherence scores as no caching, on every prompt, including the hard subset. On this evidence we conclude that **caching had little to no measurable effect on physical commonsense** in our setup, and our hypothesis that caching would lower physical commonsense is not supported.")
P("This conclusion needs a careful reading. \"No measurable effect\" means that our measuring instrument did not register any difference, not that no difference exists. The evaluator gave a PC score of 4 to all 90 videos, including videos in which a ball vanishes and reappears or hovers in mid-air (Figure 9). The results are therefore consistent with caching having no effect on physics, but they are also consistent with caching having an effect that our evaluator could not see. The next subsection looks at why the scores collapsed.")
H2("6.2 Why are the scores identical?")
P("Three features of the evaluation, one of them forced on us by our hardware, can explain why the scores did not vary.")
P("**8-bit quantization of the evaluator.** The most likely cause is that we ran VideoPhy-2-AutoEval with 8-bit weights, because the full-precision model did not fit in our GPU memory. This was our computational limit. Quantization adds small errors to every weight. For a large language model answering general questions this often has little effect, but the judge's decision between neighbouring scores, such as 3, 4 or 5, can depend on small differences in its internal activations. If quantization flattens those differences, the model will tend to fall back on its single most likely answer. The PC question makes this especially likely, because it contains no caption: the only information that distinguishes one video from another is visual, and if that signal is weakened the model gives the same answer every time. A PC of exactly 4 on all 90 videos is what such a collapse would look like.")
P("**Coarse visual input.** The judge sees 32 frames resized to 224×224 pixels, from videos of 81 frames at 832×480. This removes more than 60% of the frames and about 87% of the pixels in each frame. Brief physics events, such as the moment of contact in a bounce or a ball disappearing for a few frames, may not survive this down-sampling, so even a full-precision judge may miss some of the differences caching could cause.")
P("**Reliance on the caption for semantic adherence.** The SA scores were identical across settings on all 30 prompts, even though the three videos for each prompt show different scenes. If the three scores for a prompt were independent and followed the observed distribution (23 scores of 2, 5 of 3 and 2 of 4), the chance that all three agree on a single prompt would be about 0.46, and the chance that they agree on all 30 prompts would be about 0.46³⁰, or roughly 6 in 100 billion. The identical scores are therefore not a coincidence. They indicate that the SA score was decided mainly by the caption, which is the same in all three settings, rather than by the video. Again, a weakened visual signal after quantization would produce exactly this pattern.")
P("We also checked the evaluation inputs. The score files point to each setting's own video folder, and the videos themselves differ strongly (Section 5.5), so the identical scores do not come from scoring the same files three times. A small pipeline error cannot be completely ruled out without re-running the evaluation, but the evidence points to the evaluator's insensitivity. The clearest test would be to re-run AutoEval in full precision on a larger GPU and to compare its scores with human ratings on a subset of videos.")
H2("6.3 EasyCache gives the best trade-off")
P("EasyCache was the clear practical winner. Its median time per video was 478 s against 828 s for the baseline, it was faster on 24 of 30 prompts, and in its typical runs (median 443 s) it was about 1.8 times faster than the typical uncached run (median 807 s). This is close to the 2 to 3 times speed-ups its authors report. As far as our evaluator could tell, these faster videos were of the same quality, with identical SA, PC and joint scores. EasyCache's advantage is not statistically significant across all prompts (p = 0.08), but this is driven by nine unusually slow runs, which we attribute to the run environment rather than to the method (Section 6.5). EasyCache's adaptive, calibration-free design is a likely reason it worked well on our setup without any tuning.")
H2("6.4 Why was TeaCache slower?")
P("TeaCache's median time (1224 s) was higher than the baseline's, which is the opposite of what a caching method should do. Its fast runs show that the method itself does save time: its 14 runs under 1,000 s had a median of 481 s, a speed-up of about 1.7 times over the typical baseline run. So the high median comes from the other half of its runs, which took between 1,000 and 3,700 s. We see three possible explanations, which our data cannot fully separate:")
B([
    "**Run conditions.** The baseline should take about the same time for every prompt, yet several baseline runs took four to ten times longer than usual. This shows that some runs were slowed by factors outside the method, such as GPU memory pressure, other processes on the machine or thermal throttling. TeaCache may simply have been affected by such slowdowns on more of its runs.",
    "**Calibration mismatch.** TeaCache's decision depends on a polynomial fitted offline for a particular model and sampling setup. If the provided coefficients do not match our exact settings, the method may skip fewer steps than intended, leaving it with little speed-up and the small extra cost of computing its decision signal at every step.",
    "**Threshold choice.** We used a single threshold. A more conservative threshold skips fewer steps, which reduces the speed-up; a threshold sweep would show how much speed TeaCache can deliver on this model.",
])
H2("6.5 Variation in generation time")
P("Without caching, the model performs the same computation for every prompt, so its time should be nearly constant. Yet while 20 of its 30 runs fell within 755 to 1,000 s, three took more than 3,000 s and one took 8,311 s, and similar slow runs appear in both cached settings (one for TeaCache and four for EasyCache above 3,000 s). Because each video was generated only once, a single slow run counts fully, which is why we rely on medians and why the means in Table 4 should be read with care.")
H2("6.6 Seeds and paired comparison")
P("All three settings were configured with the same random seed, with the intention of producing paired videos that differ only through caching. The fidelity results suggest that this pairing did not happen in practice. With identical initial noise, caching would change details but keep the scene, so cached and uncached videos would look alike, typically with PSNR values above 20 dB. Instead, our cached videos have PSNR around 9 dB and SSIM around 0.4, and Figures 8 to 10 show different compositions from the very first frame. The initial noise was therefore most likely different between settings, for example if the seed value was not passed through to the sampler in one or more of the generation runs.")
P("This affects how the results can be read. Each prompt's three videos are best seen as independent samples, so differences between them mix the effect of caching with ordinary sampling randomness, and one sample per prompt is not enough to separate the two. Since the judge gave identical scores anyway, this does not change our main conclusion, but the comparison is between settings on average rather than strictly paired. Tang et al. (2026) show that the initial noise itself can affect physical plausibility, so a future study should verify that the noise is shared, for example by checking that the first frames match.")

# =====================================================================
# 7 LIMITATIONS
# =====================================================================
H1("7. Limitations")
B([
    "**Quantized evaluator.** VideoPhy-2-AutoEval was run with 8-bit weights because of our GPU memory limit. This is the most likely reason the scores did not vary, and it limits what the scores can tell us about physics.",
    "**Coarse evaluator input.** The judge sees 32 frames at 224×224, which can hide brief or small physics errors.",
    "**Small sample.** Only 30 prompts with one video each per setting were used, and they were the first 30 prompts of the benchmark rather than a random sample. Only 10 came from the hard subset.",
    "**Single timing run.** Each video was timed once, on a machine where some runs were much slower than others, so individual times are noisy.",
    "**Unshared initial noise.** Although the seed was configured to be the same, the videos for each prompt differ from the first frame, so the comparison is not strictly paired.",
    "**One model and one configuration per method.** We tested only Wan2.1 T2V-1.3B at 480p and a single threshold for each caching method.",
    "**No human ratings.** We did not have human judgements to check the automatic scores against.",
])

# =====================================================================
# 8 FUTURE WORK
# =====================================================================
H1("8. Future Work")
B([
    "**Run the evaluator in full precision** on a GPU with enough memory, and compare its scores with the 8-bit scores on the same 90 videos. This directly tests whether quantization caused the collapse.",
    "**Validate the judge with human ratings** on a subset of videos, using the same SA and PC questions as VideoPhy-2.",
    "**Make the comparison paired.** Verify that all settings share the same initial noise (the first frames should match), then measure PSNR, SSIM and LPIPS against the uncached video alongside the physics scores.",
    "**Use more samples:** several seeds per prompt and a larger prompt set, including the full hard subset, so that differences can be tested for significance.",
    "**Sweep the caching thresholds** to map out the speed–physics trade-off curve for each method, rather than a single point.",
    "**Control the timing environment:** repeat runs, interleave settings, warm up the GPU and record GPU use.",
    "**Test larger models**, such as Wan2.1 14B or HunyuanVideo, where caching saves more time and where more detailed physics may be at stake.",
])

# =====================================================================
# 9 CONCLUSION
# =====================================================================
H1("9. Conclusion")
P("This project asked whether training-free caching makes video diffusion models less physically plausible, using 90 Wan2.1 videos from 30 VideoPhy-2 prompts scored by VideoPhy-2-AutoEval.")
P("Two findings stand out. First, **the automatic scores did not change with caching**: every setting received the same semantic adherence score on every prompt and a physical commonsense score of 4 on every video, so within this evaluation caching had little to no effect on physical commonsense. Second, **EasyCache produced videos of the same assessed quality in less time**, with a median of 478 s per video against 828 s without caching, while TeaCache was, for reasons we could not fully pin down, slower than the baseline in our runs.")
P("The evaluation also showed its own limits. The judge, run with 8-bit weights because of our computational limit, gave identical scores to videos that are visibly different and sometimes clearly unphysical. Our results therefore show that caching does not harm physics as far as a quantized automatic judge can tell, and that EasyCache is a safe and effective way to speed up generation on this model. Whether caching affects physics in ways a stronger judge or a human would notice remains an open question, and the steps in Section 8 describe how to answer it.")

# =====================================================================
# REFERENCES
# =====================================================================
H1("References")
refs = [
    "Bansal, H., Lin, Z., Xie, T., Zong, Z., Yarom, M., Bitton, Y., Jiang, C., Sun, Y., Chang, K.-W., & Grover, A. (2024a). VideoCon: Robust video-language alignment via contrast captions. *CVPR 2024*.",
    "Bansal, H., Lin, Z., Xie, T., Zong, Z., Yarom, M., Bitton, Y., Jiang, C., Sun, Y., Chang, K.-W., & Grover, A. (2024b). VideoPhy: Evaluating physical commonsense for video generation. arXiv:2406.03520.",
    "Bansal, H., Peng, C., Bitton, Y., Goldenberg, R., Grover, A., & Chang, K.-W. (2026). VideoPhy-2: A challenging action-centric physical commonsense evaluation in video generation. *ICLR 2026*.",
    "Chen, P., Shen, M., Ye, P., Cao, J., Tu, C., Bouganis, C.-S., Zhao, Y., & Chen, T. (2024). Δ-DiT: A training-free acceleration method tailored for diffusion transformers. arXiv:2406.01125.",
    "Dettmers, T., Lewis, M., Belkada, Y., & Zettlemoyer, L. (2022). LLM.int8(): 8-bit matrix multiplication for transformers at scale. *NeurIPS 2022*.",
    "Ho, J., Jain, A., & Abbeel, P. (2020). Denoising diffusion probabilistic models. *NeurIPS 2020*.",
    "Lipman, Y., Chen, R. T. Q., Ben-Hamu, H., Nickel, M., & Le, M. (2023). Flow matching for generative modeling. *ICLR 2023*.",
    "Liu, F., Zhang, S., Wang, X., Wei, Y., Qiu, H., Zhao, Y., Zhang, Y., Ye, Q., & Wan, F. (2025a). Timestep embedding tells: It's time to cache for video diffusion model. *CVPR 2025*, 7353–7363.",
    "Liu, J., Wang, X., Lin, Y., et al. (2025b). A survey on cache methods in diffusion models: Toward efficient multi-modal generation. arXiv:2510.19755.",
    "Lu, C., Zhou, Y., Bao, F., Chen, J., Li, C., & Zhu, J. (2022). DPM-Solver: A fast ODE solver for diffusion probabilistic model sampling in around 10 steps. *NeurIPS 2022*.",
    "Ma, X., Fang, G., & Wang, X. (2024). DeepCache: Accelerating diffusion models for free. *CVPR 2024*.",
    "Meng, F., Liao, J., Tan, X., Shao, W., Lu, Q., Zhang, K., Cheng, Y., Li, D., Qiao, Y., & Luo, P. (2024). Towards world simulator: Crafting physical commonsense-based benchmark for video generation. arXiv:2410.05363.",
    "Motamed, S., Culp, L., Swersky, K., Jaini, P., & Geirhos, R. (2025). Do generative video models understand physical principles? arXiv:2501.09038.",
    "Peebles, W., & Xie, S. (2023). Scalable diffusion models with transformers. *ICCV 2023*.",
    "Salimans, T., & Ho, J. (2022). Progressive distillation for fast sampling of diffusion models. *ICLR 2022*.",
    "Selvaraju, P., Ding, T., Chen, T., Zharkov, I., & Liang, L. (2024). FORA: Fast-forward caching in diffusion transformer acceleration. arXiv:2407.01425.",
    "Song, J., Meng, C., & Ermon, S. (2021). Denoising diffusion implicit models. *ICLR 2021*.",
    "Song, Y., Dhariwal, P., Chen, M., & Sutskever, I. (2023). Consistency models. *ICML 2023*.",
    "Tang, C., Zhong, L., & Ding, F. (2026). Seeking physics in diffusion noise. arXiv:2603.14294.",
    "Wan Team (2025). Wan: Open and advanced large-scale video generative models. arXiv:2503.20314.",
    "Ye, Q., Xu, H., Xu, G., Ye, J., Yan, M., Zhou, Y., et al. (2023). mPLUG-Owl: Modularization empowers large language models with multimodality. arXiv:2304.14178.",
    "Zhao, X., Jin, X., Wang, K., & You, Y. (2024). Real-time video generation with pyramid attention broadcast. arXiv:2408.12588.",
    "Zhou, X., Liang, D., Chen, K., Feng, T., Chen, X., Lin, H., Ding, Y., Tan, F., Zhao, H., & Bai, X. (2025). Less is enough: Training-free video diffusion acceleration via runtime-adaptive caching. arXiv:2507.02860.",
]
for ref in refs:
    p = doc.add_paragraph(); add_runs(p, ref)
    p.paragraph_format.left_indent = Inches(0.35); p.paragraph_format.first_line_indent = Inches(-0.35)
    p.paragraph_format.space_after = Pt(4); p.paragraph_format.line_spacing = 1.0
    for r in p.runs: r.font.size = Pt(10)

# =====================================================================
# APPENDICES
# =====================================================================
page_break()
H1("Appendix A. Per-prompt results")
P("Generation time in seconds for each setting, and the AutoEval scores. SA and PC were identical across the three settings for every prompt, so they are listed once. “Hard” marks prompts from the VideoPhy-2 hard subset.", align=WD_ALIGN_PARAGRAPH.LEFT)
rowsA = [["#", "Action", "Hard", "No cache (s)", "TeaCache (s)", "EasyCache (s)", "SA", "PC"]]
for i, (x, y) in enumerate(zip(res, ev)):
    rowsA.append([i, y["action"], "Yes" if y["is_hard"] == "1" else "", f'{float(x["gen_time_baseline"]):.0f}',
                  f'{float(x["gen_time_teacache"]):.0f}', f'{float(x["gen_time_easycache"]):.0f}',
                  f'{float(x["sa_baseline"]):.0f}', f'{float(x["pc_baseline"]):.0f}'])
table(rowsA, [0.35, 2.35, 0.5, 0.85, 0.85, 0.85, 0.35, 0.35], "Per-prompt generation time and AutoEval scores.", size=8.5,
      align={k: WD_ALIGN_PARAGRAPH.CENTER for k in range(2, 8)})

page_break()
H1("Appendix B. Prompts")
P("The short caption of each prompt, used for judging semantic adherence. Generation used the longer upsampled version of each caption.", align=WD_ALIGN_PARAGRAPH.LEFT)
rowsB = [["#", "Short caption"]] + [[i, x["caption"]] for i, x in enumerate(res)]
table(rowsB, [0.35, 5.85], "The 30 VideoPhy-2 prompts used in this study.", size=8.5)

doc.save(OUT)
print("saved", OUT)
