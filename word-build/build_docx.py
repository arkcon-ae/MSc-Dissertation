#!/usr/bin/env python3
"""Port the drafted dissertation content (prelims + Ch1 + Ch2) into the official
MACE Word template, preserving its styles, title page, logo and live TOC field."""
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

TEMPLATE = "MSc final dissertation Microsoft Word template MACE.docx"
OUT = "10945252.docx"
FIG = "word-build/figures/"

doc = Document(TEMPLATE)
body = doc.element.body

def para_text(p):
    return ''.join(t.text or '' for t in p._p.iter(qn('w:t')))

def set_para_text(p, text):
    """Replace all text in a paragraph, keeping its first run's formatting."""
    runs = p.runs
    if not runs:
        p.add_run(text); return
    runs[0].text = text
    for r in runs[1:]:
        r.text = ''

# ---- locate key paragraphs by current text ---------------------------------
paras = doc.paragraphs
def find(pred, start=0):
    for i in range(start, len(paras)):
        if pred(paras[i]):
            return i
    return -1

# ---------------------------------------------------------------------------
# A. Title page field edits
# ---------------------------------------------------------------------------
for p in paras:
    t = para_text(p)
    if t.strip() == "MSc final dissertation Microsoft Word template MACE":
        set_para_text(p, "Development of a Mini Airship with a Foamboard "
                         "Exoskeleton for Surveillance and Terrain Mapping")
    elif t.startswith("Master of Science in Advanced Manufacturing"):
        set_para_text(p, "Master of Science in Aerospace Engineering")
    elif t.strip() == "2023":
        set_para_text(p, "2026")
    elif t.strip() == "1234567":
        set_para_text(p, "10945252")

# add supervisor + department after "School of Engineering"
i_school = find(lambda p: para_text(p).strip() == "School of Engineering")
if i_school != -1:
    school_p = paras[i_school]
    def add_centered_after(ref_p, text):
        new = ref_p.insert_paragraph_before(text)  # placeholder
        # move it to AFTER ref_p
        ref_p._p.addnext(new._p)
        new.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for r in new.runs:
            r.font.size = Pt(12)
        return new
    add_centered_after(school_p, "Department of Mechanical and Aerospace Engineering")
    add_centered_after(school_p, "Supervisor: Dr S. Olutunde Oyadiji")

# ---------------------------------------------------------------------------
# B. Word count
# ---------------------------------------------------------------------------
i_wc = find(lambda p: para_text(p).strip().startswith("Word count"))
if i_wc != -1:
    set_para_text(paras[i_wc], "Word count (main body, Chapters 1\u20132 as submitted): approx. 4,900")

# ---------------------------------------------------------------------------
# C. Abstract
# ---------------------------------------------------------------------------
abstract_paras = [
"Airships are experiencing a renaissance as low-energy, long-endurance aerial platforms, motivated by the substitution of inert helium for the hydrogen that caused the catastrophic losses of the R101 (1930) and the LZ\u00a0129 Hindenburg (1937). At small scale, however, the buoyant-lift-to-structural-mass balance is adverse: envelope volume\u2014and hence lift\u2014grows with the cube of the linear dimension, whereas a poorly conceived internal frame can consume the entire lift budget before any payload is carried. This dissertation addresses the redesign and redevelopment of a mini hybrid airship whose primary structure is a lightweight exoskeleton manufactured from extruded polystyrene (XPS) foam, based on a NACA\u00a06322 aerofoil envelope truncated at 70% chord, intended for autonomous surveillance and terrain mapping.",
"The aim of the project is to determine, through a combined computational and experimental methodology, an exoskeleton configuration that minimises structural deformation while remaining within a 15\u201320\u00a0kg total-system-mass envelope compatible with UK Civil Aviation Authority Category\u00a03 operation. The methodology couples parametric SolidWorks modelling, Ansys Granta material selection and Ansys static-structural finite element analysis (FEA), with analytical buoyancy and mass-budget calculations, propulsion and avionics sizing, and a planned programme of tethered and free-flight validation.",
"This report is presented up to and including the literature review. It establishes the historical and regulatory context, defines the problem and motivation, and states the aim and objectives. A critical synthesis of the published airship literature and of four preceding University of Manchester projects identifies a specific, well-defined knowledge gap: no prior study provides a directly comparable FEA-based evaluation of two- versus three-cross-section NACA\u00a06322 XPS-foam exoskeletons under a representative buoyancy\u2013weight load case. Preliminary analysis indicates that a hollow-rib, three-cross-section frame of 8.32\u00a0kg reduces peak deformation by approximately 94% relative to a two-section baseline, motivating the experimental programme that follows.",
]
# The template abstract has: heading 'Abstract' then 'This is abstract text.' + 3 lorem paras
i_abs = find(lambda p: para_text(p).strip() == "Abstract")
# collect the following normal paragraphs until the next Non-numbered/Heading section
j = i_abs + 1
abs_body_idx = []
while j < len(paras):
    st = paras[j].style.name if paras[j].style else ""
    if st.startswith("Non-numbered") or st.startswith("Heading"):
        break
    if para_text(paras[j]).strip():
        abs_body_idx.append(j)
    j += 1
# set first three, blank the rest; insert if fewer
for k, idx in enumerate(abs_body_idx):
    if k < len(abstract_paras):
        set_para_text(paras[idx], abstract_paras[k])
    else:
        set_para_text(paras[idx], "")
if len(abstract_paras) > len(abs_body_idx):
    last = paras[abs_body_idx[-1]]
    for extra in abstract_paras[len(abs_body_idx):]:
        np = last.insert_paragraph_before(extra, style="Normal")
        last._p.addprevious(np._p)  # keep order (already before last)

# ---------------------------------------------------------------------------
# D. Declaration
# ---------------------------------------------------------------------------
i_dec = find(lambda p: para_text(p).strip() == "Declaration of originality")
if i_dec != -1:
    # next non-empty normal paragraph
    j = i_dec + 1
    while j < len(paras) and not para_text(paras[j]).strip():
        j += 1
    set_para_text(paras[j],
        "No portion of the work referred to in this dissertation has been "
        "submitted in support of an application for another degree or "
        "qualification of this or any other university or other institute of "
        "learning.")

# ---------------------------------------------------------------------------
# E. Acknowledgements
# ---------------------------------------------------------------------------
i_ack = find(lambda p: para_text(p).strip() == "Acknowledgements")
if i_ack != -1:
    j = i_ack + 1
    while j < len(paras) and not para_text(paras[j]).strip():
        j += 1
    set_para_text(paras[j],
        "I would like to thank my supervisor, Dr S. Olutunde Oyadiji, for his "
        "guidance throughout this project and for defining the NACA\u00a06322 "
        "exoskeleton geometry that forms its baseline. I am grateful to the "
        "technical staff of the Department of Mechanical, Aerospace and Civil "
        "Engineering for their support with the workshop, laboratory and "
        "computing facilities, and to my project partner for the collaborative "
        "effort that this group dissertation represents. Finally, I thank my "
        "family for their continued encouragement.")

# ---------------------------------------------------------------------------
# F. Remove placeholder main-matter (from 'Introduction' Heading 1 to end),
#    keeping the trailing sectPr to re-append afterwards.
# ---------------------------------------------------------------------------
sectPr = body.find(qn('w:sectPr'))
SECT_TAG = qn('w:sectPr')

# find the Introduction Heading 1 element and delete it + all following siblings
# (but never the trailing sectPr, which add_table needs and which we reuse).
intro_el = None
for p in doc.paragraphs:
    if (p.style and p.style.name == "Heading 1"
            and para_text(p).strip() == "Introduction"):
        intro_el = p._p
        break
if intro_el is not None:
    el = intro_el
    to_remove = []
    while el is not None:
        if el.tag != SECT_TAG:
            to_remove.append(el)
        el = el.getnext()
    for el in to_remove:
        body.remove(el)

# ---------------------------------------------------------------------------
# Content-building helpers (append at end; sectPr re-added last)
# ---------------------------------------------------------------------------
def h1(t): doc.add_paragraph(t, style="Heading 1")
def h2(t): doc.add_paragraph(t, style="Heading 2")
def h3(t): doc.add_paragraph(t, style="Heading 3")
def para(t): doc.add_paragraph(t, style="Normal")

def quote(t):
    p = doc.add_paragraph(t, style="Quote")
    return p

def equation(expr, num):
    p = doc.add_paragraph(style="Normal")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(expr); r.italic = True
    r2 = p.add_run("\t\t(" + num + ")")

def figure(img, caption, width=6.0):
    doc.add_picture(FIG + img, width=Inches(width))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph(caption, style="Caption")

def table_caption(t):
    doc.add_paragraph(t, style="Caption")

def table(headers, rows, widths=None):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    hdr = t.rows[0].cells
    for i, htxt in enumerate(headers):
        hdr[i].text = ""
        run = hdr[i].paragraphs[0].add_run(htxt)
        run.bold = True
        hdr[i].paragraphs[0].style = doc.styles["Normal"]
    for row in rows:
        cells = t.add_row().cells
        for i, val in enumerate(row):
            cells[i].text = ""
            cells[i].paragraphs[0].add_run(val)
            cells[i].paragraphs[0].style = doc.styles["Normal"]
    return t

# ===========================================================================
# CHAPTER 1 — INTRODUCTION
# ===========================================================================
h1("Introduction")

h2("Background and Context")
para("An airship is a lighter-than-air (LTA) vehicle that derives the majority of "
"its lift not from forward motion, as a fixed-wing aircraft does, but from the "
"static buoyancy of a large envelope filled with a gas less dense than the "
"surrounding air. The governing principle is that of Archimedes: an immersed body "
"experiences an upthrust equal to the weight of the fluid it displaces. For an "
"envelope of volume V immersed in air of density \u03c1_air and filled with a lifting "
"gas of density \u03c1_gas, the net (usable) lift is given by Equation (1.1), so that, "
"unlike a heavier-than-air craft, an airship can remain aloft with its propulsion "
"switched off. This single property\u2014the decoupling of altitude-keeping from power "
"expenditure\u2014is the source of both the enduring appeal of the airship and the "
"renewed research interest of the last two decades (Liao and Pasternak, 2009; "
"Stockbridge et al., 2012). The buoyancy relationship is illustrated schematically "
"in Figure 1.1.")
equation("L_net = (\u03c1_air \u2212 \u03c1_gas) \u00b7 V", "1.1")
figure("fig1_buoyancy-1.png",
"Figure 1.1  Free-body representation of the static buoyancy of an airship "
"envelope. Because the buoyant upthrust balances weight without propulsive power, "
"the airship is fundamentally a low-energy loiter platform.", width=4.2)

h3("The rise, fall and return of the airship")
para("The first \u201cgolden age\u201d of the airship, roughly 1900\u20131940, produced "
"intercontinental passenger service on rigid vehicles of remarkable scale. That "
"era ended abruptly following two disasters that remain emblematic of the "
"technology\u2019s early risks. On 5 October 1930 the British R101 crashed during its "
"maiden voyage to India, killing 48 of the 54 people on board; on 6 May 1937 the "
"German LZ\u00a0129 Hindenburg was destroyed at Lakehurst, New Jersey, killing 35 of "
"the 97 on board. In both cases the lifting gas was hydrogen, which is buoyant and "
"cheap but also flammable, and its use was central to the severity of the losses. "
"Public confidence collapsed and, with the parallel maturation of the aeroplane, "
"large-airship development was effectively abandoned for half a century (Liao and "
"Pasternak, 2009).")
para("The contemporary revival of the airship rests on two developments. First, the "
"lifting gas of choice is now helium, which is inert and non-flammable; although "
"helium provides slightly less lift per unit volume than hydrogen and is a scarce, "
"non-renewable resource, it removes the single failure mode responsible for the "
"1930 and 1937 catastrophes. Second, advances in lightweight composite and foam "
"materials, brushless electric propulsion, and small autopilot avionics have made "
"compact, controllable airships technically and economically feasible (Stockbridge "
"et al., 2012; Liu et al., 2025). Modern interest spans stratospheric high-altitude "
"long-endurance (HALE) communications platforms (Yu and Lv, 2010), sustainable "
"heavy-cargo transport that exploits prevailing winds such as the jet stream (Hunt "
"et al., 2019), and\u2014at the scale of this project\u2014small autonomous airships for "
"persistent, low-noise aerial observation.")

h3("Airship architectures and the exoskeleton concept")
para("Airships are conventionally classified by how the envelope shape is "
"maintained, as summarised in Table 1.1 and Figure 1.2. Non-rigid airships (blimps) "
"hold their form purely by the internal overpressure of the gas; they are light but "
"limited in size and prone to shape distortion. Rigid airships (of which the R101 "
"and Hindenburg were examples) carry a full internal metal framework that supports "
"separate gas cells, permitting great size at the cost of substantial structural "
"mass. Semi-rigid airships occupy the middle ground, combining a pressurised "
"envelope with a partial keel or frame (Liao and Pasternak, 2009; Stockbridge et "
"al., 2012).")
para("The vehicle studied here follows a fourth, less conventional route: an "
"exoskeleton architecture, in which a lightweight external frame carries the "
"structural and propulsion loads while a low-pressure envelope provides the lifting "
"volume. This inverts the rigid-airship logic\u2014placing the structure outside the gas "
"volume\u2014so that motors, fins and payload can be mounted directly to a stiff frame, "
"joints are accessible for assembly and inspection, and the envelope itself is "
"relieved of concentrated point loads. The design challenge is to realise such a "
"frame at a mass small enough to leave a usable lift margin.")
table_caption("Table 1.1  Classification of airships by structural principle, with "
"the exoskeleton concept adopted in this project shown for comparison.")
table(["Type", "Shape maintained by", "Structural mass", "Representative use"],
[["Non-rigid (blimp)", "Internal gas overpressure", "Very low", "Advertising, small sensors"],
 ["Semi-rigid", "Overpressure + partial keel", "Low\u2013moderate", "Sightseeing, survey"],
 ["Rigid", "Full internal framework", "High", "Historic transatlantic liners"],
 ["Exoskeleton (this work)", "External lightweight frame + low-pressure envelope", "Low (target)", "Mini surveillance / mapping"]])
figure("fig2_classification-1.png",
"Figure 1.2  Airship structural architectures. In the exoskeleton architecture "
"adopted here (right) the load-bearing frame is placed outside a low-pressure "
"envelope, rather than inside it as in a rigid airship.", width=6.2)

h2("Problem Statement")
para("The central difficulty of a mini airship is one of scaling. Buoyant lift is "
"proportional to displaced volume and therefore to the cube of a characteristic "
"length, whereas the surface area of the envelope and the length of the structural "
"members scale approximately with the square and the first power of that length, "
"respectively. Hunt et al. (2019) express this compactly as a cubic scaling law\u2014a "
"tenfold increase in linear size yields roughly a thousandfold increase in lift\u2014"
"which is highly favourable for large cargo airships but works against the small "
"vehicle. As the airship shrinks, the volume-derived lift budget contracts far "
"faster than the mass of the frame required to hold the shape, so that the "
"structure can consume the entire lift before any payload, propulsion or avionics "
"are added.")
para("This adverse balance has a direct structural consequence that is repeatedly "
"observed in practice: designers are driven either towards frames that are too "
"heavy (leaving no net lift) or towards frames that are too flexible (deforming "
"excessively under the very buoyancy that supports them). Preceding student "
"projects at the University of Manchester, reviewed in Chapter 2, illustrate both "
"failure modes\u2014an aluminium frame that was structurally sound but too massive "
"(Prieto Jordan and Jimenez Acha, 2020), and later frames whose joints fractured or "
"distorted under load (Watson and Zytkowiak, 2023; Alamleh and Gadekar, 2025). The "
"problem addressed in this dissertation is therefore precisely stated as follows:")
quote("For a mini airship based on a NACA\u00a06322 aerofoil envelope, what exoskeleton "
"configuration and material selection minimise structural deformation under a "
"representative buoyancy\u2013weight load case, while keeping the total system mass low "
"enough (15\u201320\u00a0kg) to retain a usable net-lift margin and to comply with UK Civil "
"Aviation Authority Category\u00a03 limits?")

h2("Motivation")
para("Three considerations motivate the work. First, there is a clear application "
"pull: a stable, quiet, long-endurance mini airship is an attractive platform for "
"persistent surveillance and terrain mapping, offering loiter times that "
"battery-limited multirotor UAVs cannot match because buoyancy, not thrust, "
"sustains altitude. A meaningful engineering outcome of the project is therefore a "
"comparison of the airship\u2019s stability, manoeuvrability and endurance against a "
"conventional UAV of similar mass.")
para("Second, there is a materials and manufacturing opportunity. Extruded "
"polystyrene (XPS) foam and foamboard offer an exceptionally high "
"stiffness-to-weight ratio and are inexpensive, rapidly machinable and readily "
"prototyped, making them well suited to an exoskeleton whose overriding constraint "
"is mass (Liu et al., 2025; Alamleh and Gadekar, 2025). Establishing whether a foam "
"exoskeleton can meet the stiffness requirement at an acceptable mass is of value "
"beyond this single vehicle, informing lightweight-frame design for LTA systems "
"generally.")
para("Third, there is a methodological gap to close. As detailed in Chapter 2, the "
"maturation of accessible CAD and FEA tools now permits the kind of comparative, "
"simulation-led structural study that earlier airship work could not undertake "
"(Stockbridge et al., 2012), yet no prior study has applied it to a like-for-like "
"comparison of competing NACA\u00a06322 foam-exoskeleton configurations. The project is "
"thus positioned to make a specific, verifiable contribution rather than to repeat "
"established design exercises.")

h2("Aim and Objectives")
para("The overall aim of the project is:")
quote("To redesign and redevelop a mini hybrid airship with a foamboard exoskeleton, "
"and to determine\u2014through coupled CAD, finite-element and analytical analysis, "
"followed by fabrication and flight testing\u2014a structural configuration that "
"minimises deformation at minimum mass, enabling autonomous surveillance and "
"terrain mapping and a fair performance comparison against a conventional UAV of "
"similar weight.")
para("The aim carries significance beyond the immediate vehicle: it contributes to "
"the wider re-emergence of helium airships as sustainable, low-energy aerial "
"platforms (a research and industrial priority), and to the safe integration of "
"small autonomous LTA systems within the UK CAA regulatory framework (a policy "
"priority). The aim is decomposed into the objectives listed in Table 1.2, each of "
"which is deliberately linked to a specific method and expected outcome so that its "
"completion can be tested against the results reported later in the dissertation.")
table_caption("Table 1.2  Project objectives, each mapped to the method by which it "
"is pursued and the outcome against which it will be assessed. The present report "
"addresses Objectives 1 and 2 and the analytical basis of Objective 3.")
table(["#", "Objective", "Method", "Expected outcome"],
[["O1", "Develop a validated parametric CAD model of the NACA\u00a06322 truncated envelope and exoskeleton", "SolidWorks; Oyadiji (2019) geometry", "Three comparable configurations"],
 ["O2", "Select a structural material meeting the stiffness-to-weight requirement", "Ansys Granta selection", "XPS foam justified quantitatively"],
 ["O3", "Quantify buoyancy, net lift and mass budget", "Analytical ISA model; Eq. (1.1)", "Net-lift margin at 15\u201320 kg"],
 ["O4", "Compare 2- vs 3-cross-section frames structurally", "Ansys static-structural FEA", "Configuration with least deformation"],
 ["O5", "Size propulsion and avionics for autonomous flight", "Thrust/energy budgeting; ArduPilot", "Feasible control architecture"],
 ["O6", "Fabricate and validate by tethered/free flight; benchmark against a UAV", "Prototype build; flight tests", "Measured stability/manoeuvrability"]])
para("The envelope geometry underpinning Objective 1 is the NACA\u00a06322 aerofoil "
"profile, truncated at 70% of the chord as specified by Oyadiji (2019); Figure 1.3 "
"shows the profile generated from the NACA four-digit equations (6% maximum camber "
"at 30% chord, 22% maximum thickness). Truncating the slender trailing region "
"maximises the internal gas volume-to-surface-area ratio while retaining an "
"aerodynamically clean forebody\u2014a compromise whose rationale is examined critically "
"in Chapter 2.")
figure("fig3_naca-1.png",
"Figure 1.3  The NACA\u00a06322 aerofoil profile (6% camber at 30% chord, 22% "
"thickness) generated from the four-digit series equations. The dashed line marks "
"the 70%-chord truncation of Oyadiji (2019) that defines the mini-airship "
"envelope.", width=6.3)

h2("Report Structure")
para("The remainder of this report is organised as follows. Chapter 2 presents a "
"critical review of the published airship literature (Liao and Pasternak, 2009; Yu "
"and Lv, 2010; Stockbridge et al., 2012; Hunt et al., 2019; Singh, 2024; Liu et "
"al., 2025) and of the sequence of preceding University of Manchester projects "
"(Oyadiji, 2019; Prieto Jordan and Jimenez Acha, 2020; Watson and Zytkowiak, 2023; "
"Alamleh and Gadekar, 2025), organised around the themes of structure and FEA, "
"geometry and buoyancy scaling, materials, and control; it closes by articulating "
"the specific knowledge gap that the project addresses. Subsequent chapters (not "
"included in the present submission) will detail the methodology, the "
"finite-element and buoyancy results, their discussion against the aim and "
"objectives, and the conclusions and recommendations for the fabrication and "
"flight-test programme.")

# ===========================================================================
# CHAPTER 2 — LITERATURE REVIEW
# ===========================================================================
h1("Literature Review")

h2("Introduction and Scope of the Review")
para("This chapter critically examines the body of knowledge on which the project "
"builds, with the deliberate aim of moving from a broad understanding of airship "
"engineering towards the narrow, well-defined gap that the dissertation addresses. "
"The review is organised thematically rather than chronologically. It first "
"establishes how structural analysis of airships has been conducted and how the "
"finite-element method (FEA) became the dominant tool (Section 2.2); it then treats "
"envelope geometry, configuration and the buoyancy scaling law that makes "
"miniaturisation difficult (Section 2.3); it surveys the lightweight materials that "
"make a foam exoskeleton plausible (Section 2.4); it considers multi-lobed and "
"hybrid geometries (Section 2.5) and the propulsion, avionics and control context "
"(Section 2.6). Attention then turns to the four preceding University of Manchester "
"(UoM) projects that form the immediate lineage of this work (Section 2.7). "
"Finally, Section 2.8 synthesises the evidence and states the knowledge gap, and "
"Section 2.9 summarises. A timeline of the principal sources is given in Figure "
"2.1, and the published literature and the UoM lineage are summarised in Tables 2.1 "
"and 2.2 respectively.")
figure("fig4_timeline-1.png",
"Figure 2.1  Timeline of the principal sources reviewed. Published airship "
"literature (above the axis) provides the theoretical and methodological "
"foundation; the University of Manchester lineage (below) provides the direct "
"design precedents that this project continues.", width=6.4)

h2("Structural Research and Finite-Element Methods in Airship Design")
para("The most authoritative starting point is the review by Liao and Pasternak "
"(2009), which surveys structural research and development across rigid, semi-rigid "
"and non-rigid hulls and remains the closest structural precedent to the present "
"exoskeleton study. Its principal value is in framing the airship structural "
"problem as a trade between shape retention and mass: rigid frameworks buy size and "
"load-carrying capability at a heavy mass penalty, while non-rigid envelopes are "
"light but structurally limited. Liao and Pasternak also document the migration of "
"airship structural analysis from analytical and empirical methods towards "
"numerical simulation. The limitation of the review, from the perspective of this "
"project, is that it is concentrated on full-scale vehicles; the mass penalties it "
"describes are precisely those that become dominant at mini scale, yet the "
"small-vehicle regime is not its focus. The review therefore motivates, but does "
"not itself resolve, the mini-airship structural question.")
para("Stockbridge et al. (2012) extend this picture with an explicit emphasis on the "
"enabling role of modern computational tools, reviewing developments in design, "
"structures, dynamics and energy systems. Their central and directly relevant "
"observation is that maturing CAD, CAE and FEA capability has made simulation-led "
"airship redesign feasible in a way that was not possible during the technology\u2019s "
"first era. This claim is methodologically foundational for the present work: it "
"legitimises a design process in which competing structural configurations are "
"first discriminated in silico before any material is committed. A critical "
"reading, however, notes that Stockbridge et al. survey the availability of these "
"tools rather than demonstrate a controlled comparative study using them; the gap "
"between \u201ctools now exist\u201d and \u201ctools have been used to compare like-for-like "
"mini-airship frames\u201d is exactly the space this dissertation occupies. Taken "
"together, Liao and Pasternak (2009) and Stockbridge et al. (2012) establish both "
"the structural trade-off and the FEA-led methodology that the objectives of "
"Chapter 1 operationalise.")

h2("Envelope Geometry, Configuration and the Buoyancy Scaling Law")
para("Configuration studies of high-altitude long-endurance (HALE) airships by Yu "
"and Lv (2010) contribute a systems-level understanding of the couplings between "
"envelope volume, power and payload. Although their vehicles are stratospheric and "
"solar-powered\u2014Yu and Lv find, for instance, that the required solar-array area "
"becomes infeasible when it must exceed roughly half of the envelope surface at "
"high latitude\u2014their underlying finding transfers directly to the mini scale: the "
"power\u2013volume\u2013payload balance is a binding constraint for any airship, and volume "
"is the currency in which lift is bought. This reinforces the project\u2019s decision to "
"treat the mass budget (Objective 3) as a first-class design constraint rather than "
"an afterthought.")
para("The scaling behaviour itself is articulated most clearly by Hunt et al. (2019) "
"in the context of jet-stream cargo transport. They observe that lift scales with "
"displaced volume, so that a tenfold increase in linear dimension produces "
"approximately a thousandfold increase in lift\u2014the cubic (\u201csquare\u2013cube\u201d) scaling "
"law. For large airships this is a powerful advantage; for the mini airship it is "
"the core difficulty, because the lift budget collapses far faster than the frame "
"mass as the vehicle is scaled down. Figure 2.2 plots this relationship and makes "
"explicit why structural efficiency, rather than absolute strength, is the "
"governing requirement at the scale considered here. The value of Hunt et al. "
"(2019) to this project is thus conceptual rather than quantitative: it supplies "
"the scaling argument that underlies the problem statement of Chapter 1, even "
"though its application domain (kilometre-scale hydrogen cargo airships) is far "
"removed from a 6 m helium vehicle.")
figure("fig5_scaling-1.png",
"Figure 2.2  The cubic buoyancy scaling law after Hunt et al. (2019): lift grows "
"with the cube of linear size while structural length and envelope area grow more "
"slowly. Reading the curves in reverse, at small s the lift budget diminishes far "
"faster than the structure that must be supported, which is why structural mass "
"efficiency dominates mini-airship design.", width=5.8)
para("The specific envelope geometry adopted by the UoM programme is the NACA\u00a06322 "
"aerofoil truncated at 70% chord, defined by Oyadiji (2019) (see Figure 1.3). The "
"rationale, as recorded in that internal specification, is that truncation "
"maximises the internal gas volume-to-surface-area ratio: removing the slender, "
"low-volume trailing region retains most of the enclosed volume while shortening "
"the surface that must be covered and, in an exoskeleton, framed. Oyadiji (2019) "
"further tabulates five candidate sizes from \u201csmall\u201d (3750 mm) to \u201cextra-large\u201d "
"(5500 mm) with the corresponding maximum chord thickness set at 22% of the full "
"aerofoil length. A critical observation is that this specification fixes the "
"geometry but deliberately leaves the structural realisation\u2014the number of ribs and "
"spars, whether members are solid or hollow, and the material\u2014open. It is exactly "
"these open variables that the present project resolves, which is why Oyadiji "
"(2019) is treated here not as background but as the geometric baseline for "
"Objective 1.")

h2("Materials and Construction for Lightweight LTA Structures")
para("The most recent comprehensive survey, by Liu et al. (2025), reviews advances "
"in airship structure, propulsion and aerodynamics together, and is the primary "
"source informing the project\u2019s material and propulsion choices. Its relevance is "
"twofold. First, it catalogues the shift towards lightweight materials as the "
"principal lever for improving airship structural efficiency\u2014precisely the lever "
"that a foam exoskeleton pulls. Second, by treating propulsion in the same frame as "
"structure, it supports the project\u2019s integrated approach in which motor-mount "
"provision is a structural design variable rather than a later addition. The "
"breadth of Liu et al. (2025) is also its limitation for present purposes: as a "
"review spanning the whole field, it does not evaluate any single small-scale foam "
"structure in detail, leaving the quantitative stiffness-to-weight case for XPS "
"foam to be made by the material-selection and FEA work of this project (Objectives "
"2 and 4).")
para("This gap is partially filled by the immediately preceding UoM study of Alamleh "
"and Gadekar (2025), which validated the high stiffness-to-weight ratio of "
"foamboard sandwich structures through tensile, compressive and flexural testing. "
"That result is important because it provides experimental evidence\u2014rather than "
"mere assertion\u2014that foam construction can meet a structural requirement at low "
"mass. However, Alamleh and Gadekar explicitly report that the durability of "
"adhesive joints between foam members remains unresolved, echoing a failure theme "
"that runs through the entire UoM lineage (Section 2.7). Materials selection for "
"this project therefore begins from a favourable but incomplete evidence base: the "
"bulk material is credible, but the joints\u2014where stress concentrates\u2014are the "
"outstanding risk, a point that directly shapes the FEA load cases and the case for "
"purpose-built joints.")

h2("Multi-lobed and Hybrid Geometries")
para("Singh (2024) reviews revolutionary multi-lobed hybrid airship designs that "
"depart from the conventional single-ellipsoid hull, combining buoyant and "
"aerodynamic (wing-like) lift. The direct relevance of this work is that it "
"legitimises geometries composed of multiple lateral lobes and, by extension, "
"motivates the comparison at the heart of this project between two- and "
"three-cross-section frames: a multi-lobed or multi-section body distributes both "
"volume and structural support differently from a single tube, with consequences "
"for stiffness that are not obvious a priori. Singh (2024) is, however, a "
"conceptual and review-level treatment of large hybrid vehicles; it does not "
"provide the mini-scale structural data needed to choose between competing rib "
"configurations. Its contribution is therefore to justify the question (how many "
"cross-sections?) that the project\u2019s FEA answers, rather than to supply the answer.")

h2("Propulsion, Avionics and Autonomous Control")
para("Although the present report concentrates on structure, the reviewed literature "
"frames the propulsion and control context in which the structure must operate. Liu "
"et al. (2025) survey propulsion advances relevant to the selection of brushless "
"electric motors and the layout of thrusters, while Yu and Lv (2010) underline that "
"energy and power provisioning cannot be separated from configuration. For a mini "
"airship, the practical implication is that motors and their mounts impose local "
"loads on the frame\u2014and, as the UoM lineage shows, these mount points are common "
"failure sites. The autonomous-control requirement (open-source flight-control "
"firmware, inertial and barometric sensing, and GPS) is well established for small "
"UAVs and transfers to airships with modified control allocation; its principal "
"structural demand is, again, secure and stiff attachment of actuators to the "
"exoskeleton. This closes the loop between the control objective (O5) and the "
"structural objective (O4): a frame that deforms at its motor mounts degrades "
"control authority regardless of the sophistication of the avionics.")

h2("The University of Manchester Mini-Airship Exoskeleton Programme")
para("The four UoM sources form a single evolving lineage, and reading them in "
"sequence reveals a consistent, unresolved failure theme that defines the "
"project\u2019s opportunity (Table 2.2). Prieto Jordan and Jimenez Acha (2020) developed "
"a mini airship with an aluminium 6063-T6 exoskeleton, validated by FEA in Abaqus "
"CAE. The frame was structurally adequate but its mass was excessive, forcing a "
"larger envelope to recover lift; critically, off-the-shelf \u201cgreenhouse\u201d "
"connectors fractured under load. This is the first appearance of the two coupled "
"problems\u2014excess mass and weak joints\u2014that recur throughout the lineage.")
para("Watson and Zytkowiak (2023) responded principally to the manufacturing and "
"assembly dimension, identifying two-to-three-hour assembly bottlenecks and, more "
"seriously, structural failures caused by manual tube bending; they proposed "
"revised spar mechanisms and Betaflight-based avionics. The persistence of joint- "
"and member-level failure, now attributed to fabrication method rather than "
"material, shows that the problem is not solved by changing metal alloy alone. "
"Alamleh and Gadekar (2025) then shifted the material paradigm entirely towards "
"foamboard sandwich structures, demonstrating a favourable stiffness-to-weight "
"ratio through mechanical testing, but\u2014as noted in Section 2.4\u2014left adhesive-joint "
"durability unresolved. Across three generations, therefore, the locus of failure "
"has consistently been the joints and discrete members, even as the material has "
"changed from aluminium to foam. Oyadiji (2019) supplies the geometric constant "
"that ties the lineage together, fixing the NACA\u00a06322 truncated envelope on which "
"all the later structural work is hung.")
table_caption("Table 2.1  Summary of the published airship literature reviewed, "
"with each source\u2019s contribution and its principal limitation for the present "
"project.")
table(["Source", "Year", "Contribution to this project", "Principal limitation"],
[["Liao and Pasternak", "2009", "Structural trade-off; FEA precedent for hulls", "Full-scale focus; mini regime not treated"],
 ["Yu and Lv", "2010", "Power\u2013volume\u2013payload coupling", "Stratospheric, solar-specific vehicles"],
 ["Stockbridge et al.", "2012", "Legitimises FEA-led redesign", "Surveys tools; no controlled comparison"],
 ["Hunt et al.", "2019", "Cubic buoyancy scaling law", "Km-scale hydrogen cargo application"],
 ["Singh", "2024", "Motivates multi-section geometry", "Conceptual; no mini-scale data"],
 ["Liu et al.", "2025", "Material & propulsion advances", "Broad review; no single-structure detail"]])
table_caption("Table 2.2  Evolution of the University of Manchester mini-airship "
"exoskeleton work, showing the persistent joint/member failure theme that this "
"project targets.")
table(["Source", "Year", "Structural approach", "Key finding / unresolved issue"],
[["Oyadiji", "2019", "NACA\u00a06322 @ 70% geometry", "Fixes geometry; leaves structure open"],
 ["Prieto Jordan and Jimenez Acha", "2020", "Aluminium 6063-T6, Abaqus FEA", "Too heavy; \u201cgreenhouse\u201d connectors fractured"],
 ["Watson and Zytkowiak", "2023", "Revised spars; assembly focus", "Manual tube bending caused failures"],
 ["Alamleh and Gadekar", "2025", "Foamboard sandwich structure", "High stiffness/weight; joints unresolved"]])

h2("Synthesis and Identification of the Knowledge Gap")
para("Bringing the strands together produces a coherent argument. The published "
"literature establishes that (i) airship structural design is fundamentally a "
"shape-retention-versus-mass trade (Liao and Pasternak, 2009); (ii) this trade is "
"now best resolved by FEA-led comparison, because the enabling tools have matured "
"(Stockbridge et al., 2012); (iii) the cubic scaling law makes structural mass "
"efficiency the governing requirement at mini scale (Hunt et al., 2019; Yu and Lv, "
"2010); (iv) lightweight foam construction is the leading means of achieving that "
"efficiency (Liu et al., 2025); and (v) multi-section geometries are a legitimate "
"and under-explored means of distributing structure and volume (Singh, 2024). The "
"UoM lineage adds a sharply focused empirical lesson: across aluminium and foam "
"generations alike, failure has repeatedly localised at the joints and discrete "
"members rather than being globally distributed (Prieto Jordan and Jimenez Acha, "
"2020; Watson and Zytkowiak, 2023; Alamleh and Gadekar, 2025), on the fixed "
"NACA\u00a06322 geometry of Oyadiji (2019).")
para("What is conspicuously absent from both bodies of work is a controlled, "
"like-for-like structural comparison of competing exoskeleton configurations on "
"this geometry. No published or UoM study evaluates two-cross-section versus "
"three-cross-section NACA\u00a06322 XPS-foam exoskeletons under a common, representative "
"buoyancy\u2013weight load case using a consistent FEA procedure, with material "
"selection justified quantitatively and the whole constrained to a 15\u201320\u00a0kg total "
"system mass compatible with UK CAA Category\u00a03 operation. The knowledge gap is "
"therefore stated as:")
quote("No prior study provides a directly comparable, FEA-based evaluation of two- "
"versus three-cross-section NACA\u00a06322 XPS-foam airship exoskeletons that "
"simultaneously (a) quantifies the deformation penalty of reduced structure, (b) "
"justifies the material selection, and (c) respects a realistic mini-airship mass "
"and regulatory budget.")
para("Preliminary analysis undertaken for this project indicates the practical "
"significance of closing this gap: a hollow-rib three-cross-section frame of "
"8.32\u00a0kg is found to reduce peak structural deformation by approximately 94% "
"relative to a two-cross-section baseline (from roughly 54 cm to 3.4 cm), while "
"remaining well within the mass budget\u2014with the residual stress concentrated, as "
"the UoM lineage would predict, at the curved members and motor-mount junctions. "
"These findings, and the CAD, material-selection and FEA methodology that produced "
"them, are developed in the chapters that follow.")

h2("Summary")
para("This chapter has synthesised the published airship literature and the "
"University of Manchester project lineage into a single line of argument leading "
"from the general structural trade-off, through the FEA-led methodology and the "
"cubic scaling law, to the specific and recurring problem of joint-localised "
"failure in mini-airship exoskeletons. It has identified a clear knowledge gap\u2014the "
"absence of a controlled FEA comparison of two- versus three-cross-section "
"NACA\u00a06322 XPS-foam frames within a realistic mass and regulatory budget\u2014and "
"linked that gap explicitly to the aim and objectives set out in Chapter 1. The "
"methodology by which the gap is addressed is presented in the next chapter.")

# ===========================================================================
# REFERENCES
# ===========================================================================
doc.add_paragraph("References", style="Non-numbered section")
refs = [
"Alamleh, Y. and Gadekar, S. (2025) The Redevelopment of a Mini Airship for the Purpose of Surveillance and Terrain Mapping. Unpublished MSc dissertation. Department of Mechanical, Aerospace and Civil Engineering, The University of Manchester.",
"Hunt, J.D., Byers, E., Balogun, A.-L., Leal Filho, W., Colling, A.V., Nascimento, A. and Wada, Y. (2019) \u2018Using the jet stream for sustainable airship and balloon transportation of cargo and hydrogen\u2019, Energy Conversion and Management: X, 3, 100016. doi:10.1016/j.ecmx.2019.100016.",
"Liao, L. and Pasternak, I. (2009) \u2018A review of airship structural research and development\u2019, Progress in Aerospace Sciences, 45(4\u20135), pp. 83\u201396. doi:10.1016/j.paerosci.2009.03.001.",
"Liu, Z., Qi, X., Wang, Z. et al. (2025) \u2018Advancements in airship design and construction: a comprehensive review of structure, propulsion, and aerodynamics\u2019, Proc. SPIE 13691, Third International Conference on Advanced Materials and Equipment Manufacturing (AMEM 2024), 136912W. doi:10.1117/12.3069654.",
"Oyadiji, S.O. (2019) Nominal Specifications for Exoskeleton UAVs based on NACA6322 Truncated @ 70% Chord Width. Internal document. Department of Mechanical, Aerospace and Civil Engineering, The University of Manchester.",
"Prieto Jordan, A.N. and Jimenez Acha, D. (2020) Development of a Mini Airship for Surveillance and Terrain Mapping. Unpublished MEng dissertation. Department of Mechanical, Aerospace and Civil Engineering, The University of Manchester.",
"Singh, B. (2024) \u2018Revolutionary Airship Design: The Dawn of Multi-lobed Hybrid Airships\u2019, The Aeronautical Journal, 128(1319).",
"Stockbridge, C., Ceruti, A. and Marzocca, P. (2012) \u2018Airship Research and Development in the Areas of Design, Structures, Dynamics and Energy Systems\u2019, International Journal of Aeronautical and Space Sciences, 13(2), pp. 170\u2013187. doi:10.5139/IJASS.2012.13.2.170.",
"Watson, D. and Zytkowiak, N. (2023) Development of an Airship for the Purpose of Surveillance and Terrain Mapping. Unpublished dissertation. Department of Mechanical, Aerospace and Civil Engineering, The University of Manchester.",
"Yu, D. and Lv, X. (2010) \u2018Configurations analysis for high-altitude/long-endurance airships\u2019, Aircraft Engineering and Aerospace Technology, 82(1), pp. 48\u201359. doi:10.1108/00022661011028119.",
]
for r in refs:
    p = doc.add_paragraph(r, style="Normal")
    p.paragraph_format.space_after = Pt(6)

# ===========================================================================
# APPENDICES (required placeholders per Handbook 5.5)
# ===========================================================================
doc.add_paragraph("Appendix A  Project Outline and Risk Assessment", style="Non-numbered section")
para("The two-page project outline and the health-and-safety risk assessment "
"submitted at the start of the project are required in Appendix A (Handbook \u00a75.5) "
"and will be inserted here in the final submission.")
doc.add_paragraph("Appendix B  Supplementary Material", style="Non-numbered section")
para("Supplementary CAD models, MATLAB buoyancy scripts and FEA result files will "
"be referenced here in the final submission.")

# ---- move all newly generated content (currently after sectPr) to before it,
#      so the section properties remain the last child of the body -----------
if sectPr is not None:
    following = []
    el = sectPr.getnext()
    while el is not None:
        following.append(el)
        el = el.getnext()
    for el in following:
        body.remove(el)
        sectPr.addprevious(el)

doc.save(OUT)
print("Saved", OUT)
