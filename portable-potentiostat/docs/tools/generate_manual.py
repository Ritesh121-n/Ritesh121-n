#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Generates Portable_Potentiostat_Design_Manual.docx"""
import re
from docx import Document
from docx.shared import Pt, Inches, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.enum.section import WD_SECTION

ASSETS = "/home/user/Ritesh121-n/portable-potentiostat/docs/assets"
FIRMWARE_PATH = "/home/user/Ritesh121-n/portable-potentiostat/firmware/portable_potentiostat.ino"
OUT_PATH = "/home/user/Ritesh121-n/portable-potentiostat/docs/Portable_Potentiostat_Design_Manual.docx"

INK = RGBColor(0x1B, 0x24, 0x20)
MUTED = RGBColor(0x5B, 0x68, 0x63)
ACCENT = RGBColor(0xA8, 0x58, 0x22)
GREEN = RGBColor(0x2F, 0x7A, 0x5C)

doc = Document()

# ---------------------------------------------------------------- styles
sec = doc.sections[0]
sec.page_width = Inches(8.5)
sec.page_height = Inches(11)
sec.left_margin = sec.right_margin = Inches(1)
sec.top_margin = sec.bottom_margin = Inches(0.9)

styles = doc.styles

normal = styles["Normal"]
normal.font.name = "Calibri"
normal.font.size = Pt(11)
normal.font.color.rgb = INK
normal.paragraph_format.space_after = Pt(8)
normal.paragraph_format.line_spacing = 1.22
rpr = normal.element.get_or_add_rPr()
rFonts = rpr.find(qn('w:rFonts'))
if rFonts is None:
    rFonts = OxmlElement('w:rFonts')
    rpr.append(rFonts)
rFonts.set(qn('w:eastAsia'), 'Calibri')

for lvl, size, color, before, after in [
    (1, 20, ACCENT, 30, 12),
    (2, 15, INK, 22, 8),
    (3, 12.5, GREEN, 16, 6),
]:
    st = styles[f"Heading {lvl}"]
    st.font.name = "Calibri"
    st.font.size = Pt(size)
    st.font.bold = True
    st.font.color.rgb = color
    st.paragraph_format.space_before = Pt(before)
    st.paragraph_format.space_after = Pt(after)
    st.paragraph_format.keep_with_next = True
    st.paragraph_format.page_break_before = False

styles["Heading 1"].paragraph_format.page_break_before = True

if "Code" not in [s.name for s in styles]:
    code_style = styles.add_style("Code", 1)  # WD_STYLE_TYPE.PARAGRAPH = 1
    code_style.base_style = styles["Normal"]
    code_style.font.name = "Consolas"
    code_style.font.size = Pt(8.5)
    code_style.font.color.rgb = INK
    code_style.paragraph_format.space_after = Pt(0)
    code_style.paragraph_format.line_spacing = 1.0

if "Caption2" not in [s.name for s in styles]:
    cap_style = styles.add_style("Caption2", 1)
    cap_style.base_style = styles["Normal"]
    cap_style.font.size = Pt(9.5)
    cap_style.font.italic = True
    cap_style.font.color.rgb = MUTED
    cap_style.paragraph_format.space_after = Pt(16)
    cap_style.paragraph_format.space_before = Pt(4)

# ---------------------------------------------------------------- helpers
def shade_paragraph(paragraph, hexcolor):
    pPr = paragraph._p.get_or_add_pPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), hexcolor)
    pPr.append(shd)

def h1(text):
    doc.add_heading(text, level=1)

def h2(text):
    doc.add_heading(text, level=2)

def h3(text):
    doc.add_heading(text, level=3)

def p(text, justify=True, italic=False, bold=False):
    para = doc.add_paragraph()
    para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY if justify else WD_ALIGN_PARAGRAPH.LEFT
    run = para.add_run(text)
    run.italic = italic
    run.bold = bold
    return para

def body(text):
    """Split a multi-paragraph triple-quoted block on blank lines."""
    for para_text in re.split(r"\n\s*\n", text.strip()):
        para_text = re.sub(r"\s+", " ", para_text.strip())
        if para_text:
            p(para_text)

def bullets(items):
    for it in items:
        para = doc.add_paragraph(style="List Bullet")
        para.add_run(it)

def numbered(items):
    for it in items:
        para = doc.add_paragraph(style="List Number")
        para.add_run(it)

def table(headers, rows, widths=None):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Light Grid Accent 1"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = t.rows[0].cells
    for i, htext in enumerate(headers):
        hdr[i].text = ""
        run = hdr[i].paragraphs[0].add_run(htext)
        run.bold = True
        run.font.size = Pt(9.5)
    for row in rows:
        cells = t.add_row().cells
        for i, val in enumerate(row):
            cells[i].text = ""
            r = cells[i].paragraphs[0].add_run(str(val))
            r.font.size = Pt(9.5)
    if widths:
        for row in t.rows:
            for i, w in enumerate(widths):
                row.cells[i].width = Inches(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(6)
    return t

def image(fname, caption, width=6.2):
    doc.add_picture(f"{ASSETS}/{fname}", width=Inches(width))
    last = doc.paragraphs[-1]
    last.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap = doc.add_paragraph(caption, style="Caption2")
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER

def code_block(text, shade="F2EFE8"):
    for line in text.split("\n"):
        para = doc.add_paragraph(style="Code")
        shade_paragraph(para, shade)
        para.add_run(line if line.strip() else " ")

def pagebreak():
    doc.add_page_break()

def add_field(paragraph, field_code, display_text):
    run = paragraph.add_run()
    fld_begin = OxmlElement('w:fldChar'); fld_begin.set(qn('w:fldCharType'), 'begin')
    instr = OxmlElement('w:instrText'); instr.set(qn('xml:space'), 'preserve'); instr.text = field_code
    fld_sep = OxmlElement('w:fldChar'); fld_sep.set(qn('w:fldCharType'), 'separate')
    t = OxmlElement('w:t'); t.text = display_text
    fld_end = OxmlElement('w:fldChar'); fld_end.set(qn('w:fldCharType'), 'end')
    run._r.append(fld_begin)
    run2 = paragraph.add_run(); run2._r.append(instr)
    run3 = paragraph.add_run(); run3._r.append(fld_sep)
    run4 = paragraph.add_run(); run4._r.append(t)
    run5 = paragraph.add_run(); run5._r.append(fld_end)

# ==================================================================
# COVER PAGE
# ==================================================================
for _ in range(3):
    doc.add_paragraph()
title_p = doc.add_paragraph()
title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = title_p.add_run("PORTABLE POTENTIOSTAT")
r.font.size = Pt(34); r.font.bold = True; r.font.color.rgb = ACCENT; r.font.name = "Calibri"

sub_p = doc.add_paragraph()
sub_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = sub_p.add_run("and Galvanostat Design Manual")
r.font.size = Pt(20); r.font.color.rgb = INK

sub2 = doc.add_paragraph()
sub2.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = sub2.add_run("ESP32  ·  LM324N  ·  CJMCU-2662 (LM2662)")
r.font.size = Pt(14); r.font.color.rgb = MUTED; r.italic = True

doc.add_paragraph()
sub3 = doc.add_paragraph()
sub3.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = sub3.add_run("Cyclic Voltammetry · Linear Sweep Voltammetry · Differential Pulse Voltammetry\nChronoamperometry · Chronopotentiometry · Chronocoulometry\nElectrochemical Impedance Spectroscopy · Mott–Schottky Analysis")
r.font.size = Pt(11.5); r.font.color.rgb = GREEN

for _ in range(6):
    doc.add_paragraph()

meta = doc.add_paragraph()
meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = meta.add_run("Engineering Design Document · Hardware Schematic, Theory of Operation,\nFirmware Reference and Validation Procedure")
r.font.size = Pt(11); r.font.color.rgb = MUTED

doc.add_paragraph()
rev = doc.add_paragraph()
rev.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = rev.add_run("Document Revision 1.0")
r.font.size = Pt(10.5); r.font.color.rgb = MUTED

pagebreak()

# ==================================================================
# REVISION HISTORY
# ==================================================================
h1("Revision History")
table(
    ["Rev", "Description", "Sections affected"],
    [
        ["1.0", "Initial release: full analog front-end design, firmware for all eight techniques, calibration procedure, BOM, validation and troubleshooting guidance.", "All"],
    ],
    widths=[0.7, 4.0, 1.5],
)
p("This document is a companion to the source files in the project repository: "
  "docs/schematic.html (interactive HTML version of the schematic and reference tables) and "
  "firmware/portable_potentiostat.ino (the complete Arduino sketch reproduced in Appendix A).")

pagebreak()

# ==================================================================
# TABLE OF CONTENTS
# ==================================================================
h1("Table of Contents")
toc_para = doc.add_paragraph()
add_field(toc_para, 'TOC \\o "1-3" \\h \\z \\u',
          "Table of contents will appear here. In Word: right-click this area and choose "
          "'Update Field', or press Ctrl+A then F9, to generate page numbers.")

pagebreak()

# ==================================================================
# EXECUTIVE SUMMARY
# ==================================================================
h1("Executive Summary")
body("""
This manual documents the complete design of a portable, USB-powered potentiostat and
galvanostat built from three active components: an ESP32 microcontroller, a single LM324N
quad operational amplifier, and a CJMCU-2662 breakout board carrying the LM2662
switched-capacitor voltage inverter. Despite the minimal parts count, the instrument
implements eight standard electroanalytical techniques — cyclic voltammetry (CV), linear
sweep voltammetry (LSV), differential pulse voltammetry (DPV), chronoamperometry (CA),
chronopotentiometry (CP), chronocoulometry (CC), electrochemical impedance spectroscopy
(EIS), and Mott–Schottky analysis — from a single, unchanging analog signal path.

The instrument's defining engineering decision is to hold the analog front end fixed and
push all technique-specific behaviour into firmware. Every technique is, electrically, one
of two things: a programmed potential waveform with a measured current response
(potentiostatic techniques), or a programmed current with a measured potential response
(the galvanostatic case, chronopotentiometry). A single four-stage operational-amplifier
loop — control amplifier, reference-electrode buffer, transimpedance amplifier, and an
analog-to-digital-converter buffer — realises both modes, with a single manual switch
selecting which node closes the feedback loop.

The CJMCU-2662 does not perform any signal processing. Its sole function is to convert the
instrument's single +5 V supply into a genuine −5 V rail, so that the LM324 runs from a
true bipolar ±5 V supply. This removes the need for a resistively-divided "virtual ground"
across the whole analog board and confines all level-shifting to the narrow boundary where
the ESP32's unipolar 0–3.3 V DAC and ADC meet the bipolar analog signal chain.

This document is organised as a design record, not merely an operating manual: each analog
stage is derived from first principles, each technique is explained in terms of the
electrochemistry it interrogates, and the firmware is documented function by function.
Readers who only need to build and calibrate the instrument can proceed directly to
Chapters 3–7 (hardware), Chapter 10 (calibration), and Appendix A (firmware). Readers who
want to understand *why* the circuit is built this way, or who intend to modify it, should
read Chapters 1 and 2 first.

The design deliberately accepts two limitations in exchange for minimal parts count: the
ESP32's native 8-bit DAC and noisy 12-bit ADC set the resolution and noise floor of every
measurement, and the software lock-in amplifier used for EIS and Mott–Schottky is reliable
only to roughly 1 kHz because it is bit-banged rather than driven by dedicated DMA hardware.
Both limitations, and the straightforward upgrade path that removes them, are discussed in
Chapter 17.
""")

pagebreak()

# ==================================================================
# CHAPTER 1 — ELECTROCHEMISTRY & POTENTIOSTAT THEORY PRIMER
# ==================================================================
h1("Chapter 1 — Electrochemistry and Potentiostat Theory Primer")

h2("1.1 The three-electrode cell")
body("""
Every technique in this instrument operates on the same physical arrangement: a
three-electrode electrochemical cell. The working electrode (WE) is where the reaction of
interest — oxidation, reduction, adsorption, charge storage — takes place, and it is the
electrode whose potential the instrument controls and whose current the instrument
measures. The counter electrode (CE) closes the current loop; current flows from the
potentiostat's control amplifier, through the CE, through the electrolyte, to the WE, and
back into the transimpedance amplifier. The reference electrode (RE) is a third electrode,
of stable and well-known potential (Ag/AgCl, saturated calomel, or similar), positioned
close to the WE and carrying essentially zero current. Because RE carries no current, it
develops no ohmic drop, and the potential measured at RE is a faithful measure of the
electrolyte potential immediately adjacent to the WE surface.

This three-electrode arrangement exists specifically to solve a problem that a
two-electrode cell cannot: in a two-electrode cell, the applied voltage is split between
the working electrode's interfacial reaction, the counter electrode's interfacial
reaction, and the ohmic drop through the solution (IR drop). There is no way to know how
much of the applied voltage actually appears at the working electrode. By sensing RE with
a high-impedance buffer and using it — not the applied terminal voltage — as the feedback
variable, the potentiostat's control loop can hold the working-electrode-to-reference
potential at a precisely known value regardless of what happens at the counter electrode
or how much of the loop voltage is consumed by uncompensated solution resistance between
CE and the bulk.

This is precisely the job of the control amplifier (U1A) described in Chapter 4: it
compares the buffered RE potential against a setpoint and drives CE until the two match,
using whatever CE voltage is required. The working electrode itself is held at a fixed
potential — in this design, true circuit ground — by the transimpedance amplifier (U1C),
so the potential difference the control loop is actually regulating is WE minus RE, which
is exactly the electrochemically meaningful quantity.
""")

h2("1.2 Faradaic current and the Butler–Volmer equation")
body("""
When the working-electrode potential is displaced from its equilibrium (open-circuit)
value by an amount η, called the overpotential, a net current flows as the electrode
reaction is driven preferentially in the oxidising or reducing direction. For a simple
one-electron redox couple, the current density is described by the Butler–Volmer equation:

i = i0 · [ exp(αnFη / RT) − exp(−(1−α)nFη / RT) ]

where i0 is the exchange current density (a measure of the intrinsic kinetic facility of
the reaction), α is the transfer coefficient (typically near 0.5), n is the number of
electrons transferred, F is the Faraday constant, R is the gas constant, and T is absolute
temperature. At small overpotentials the relationship linearises to i ≈ i0·nFη/RT, defining
the charge-transfer resistance Rct = RT/(nFi0) that appears in the Randles equivalent
circuit used throughout Chapters 1.4 and 9.7–9.8. At large overpotentials, one exponential
term dominates and the current becomes exponential in potential — the basis of Tafel
analysis, and the reason voltammetric peaks in CV, LSV and DPV rise steeply once the
overpotential exceeds a few tens of millivolts.

The instrument's job, in every potentiostatic technique, is to impose a known η (via a
known WE-vs-RE potential relative to the redox couple's formal potential E°′) and measure
the resulting Faradaic current, while the analog front end's transimpedance stage converts
that current into a voltage the ESP32's ADC can digitise.
""")

h2("1.3 Mass transport and the Nernst diffusion layer")
body("""
Butler–Volmer kinetics describe the rate at which electrons cross the electrode/solution
interface, but that rate is only half the story: the reacting species must also be
transported to the electrode surface by diffusion, convection, or migration. In a
quiescent (unstirred) cell — the normal condition for CV, LSV, DPV, CA and CC — convection
is absent and migration is suppressed by an excess of supporting electrolyte, leaving
diffusion as the dominant transport mechanism. Fick's second law then governs the
time-evolution of the concentration profile near the electrode, and its solution for a
potential step (the Cottrell equation, used in Chapter 9.4) predicts a current that decays
as t^(−1/2):

i(t) = nFAC·√(D / (πt))

where A is the electrode area, C is the bulk concentration of the electroactive species,
and D is its diffusion coefficient. This t^(−1/2) decay is the signature of a
diffusion-limited process and is what chronoamperometry (Chapter 9.4) is designed to
observe. The same diffusional impedance appears in the frequency domain as the Warburg
element (Chapter 1.4 and Chapter 9.7), and its low-frequency dominance is what gives
Nyquist plots their characteristic 45° line at low frequency.

In a stirred or flowing cell, convection adds a second transport term and the diffusion
layer reaches a finite steady-state thickness; this instrument does not include forced
convection, so all techniques are described here under the quiescent-diffusion
assumption, which is standard for benchtop and portable voltammetric work.
""")

h2("1.4 The Randles equivalent circuit")
body("""
For impedance-based techniques (EIS, Mott–Schottky) it is useful to represent the
electrode/electrolyte interface as an equivalent electrical circuit — not because the
interface literally contains resistors and capacitors, but because its small-signal
response to a sinusoidal perturbation is indistinguishable from one. The Randles circuit
(Figure 1.1) is the standard starting point: an uncompensated solution resistance Rs in
series with the parallel combination of the double-layer capacitance Cdl and a
series combination of the charge-transfer resistance Rct and the Warburg diffusional
impedance Zw.
""")
image("fig4_randles_circuit.png", "Figure 1.1 — Randles equivalent circuit. Rs is the "
      "uncompensated solution resistance between RE and WE; Cdl is the electrical double-"
      "layer capacitance at the WE surface; Rct is the charge-transfer resistance from "
      "Butler–Volmer kinetics; Zw is the Warburg element representing semi-infinite linear "
      "diffusion.")
body("""
At high perturbation frequency, Cdl short-circuits Rct+Zw and the impedance is dominated
by Rs. At intermediate frequency, the RctǁCdl combination produces the semicircle seen in
a Nyquist plot (Figure 1.2), whose diameter is Rct. At low frequency, diffusion cannot keep
up with the perturbation and Zw dominates, producing the diagnostic 45° line. Fitting a
measured spectrum to this model — or simply reading Rs, the semicircle diameter, and the
onset frequency of the Warburg line off the raw plot — is the standard way EIS data is
interpreted; Chapter 9.7 describes how this instrument's software lock-in produces the
real and imaginary impedance values needed to construct this plot.
""")
image("fig5_nyquist.png", "Figure 1.2 — Idealised Nyquist plot (−Z″ vs. Z′) for a "
      "Randles cell, showing the high-frequency kinetic semicircle and the low-frequency "
      "Warburg diffusion line.")

h2("1.5 Supporting electrolyte and migration suppression")
body("""
The Nernst-Planck equation describes three contributions to the flux of a charged species
in solution: diffusion (driven by concentration gradients), migration (driven by the
electric field), and convection (driven by bulk fluid motion). Voltammetric theory —
including every equation quoted in this chapter — implicitly assumes migration is
negligible, which is only true when the electroactive species is present at low
concentration relative to an inert "supporting" electrolyte (commonly a alkali metal salt
such as KCl, KNO3, or a buffer system) that carries the great majority of the ionic current
and collapses the electric field gradient to a thin double layer at each electrode. Typical
practice uses supporting electrolyte at 10- to 100-fold molar excess over the electroactive
species (e.g. 0.1–1 M KCl against a 1–5 mM redox couple, as suggested in Section 13.3).
Working without adequate supporting electrolyte — a common beginner's error — introduces
migration currents that distort peak shapes and shift apparent peak potentials in a way
that has nothing to do with the electrode reaction itself, and is one of the first things
to check when a CV scan looks qualitatively wrong despite a passing dummy-cell check
(Section 13.2).
""")

h2("1.6 Electrode materials and surface condition")
body("""
The working electrode's material and surface state materially affect every technique in
Chapter 9. Common WE materials include glassy carbon (chemically inert, wide potential
window, requires periodic mechanical polishing to remove fouling films), platinum (fast
electron transfer for many couples, but catalytically active toward some side reactions
such as hydrogen evolution at negative potentials), and gold (useful for thiol
self-assembled monolayer work and some biosensing applications, with its own characteristic
oxide formation/stripping behaviour at positive potentials). Counter electrodes are
typically platinum wire or mesh, chosen for chemical inertness and to avoid becoming the
current-limiting element of the cell — the CE should present a much larger surface area
than the WE so its own overpotential remains small relative to what the control loop
(Chapter 4.1) can supply. Reference electrodes are discussed in Section 15.3; their
long-term stability, not just their nominal potential, determines how much of a
measurement's apparent drift is instrumental versus electrochemical in origin.
""")

h2("1.7 Adsorption and quasi-reversible behaviour")
body("""
Sections 1.2–1.4 describe the idealised case of a simple, reversible, diffusion-controlled
redox couple with no specific interaction between the electroactive species and the
electrode surface. Real systems frequently deviate from this ideal in two common ways.
First, adsorption: when the oxidised or reduced species (or a reaction intermediate) binds
to the electrode surface, voltammetric peaks become sharper and more symmetric than the
diffusional case predicts, peak current scales linearly with scan rate rather than its
square root (Section 9.1), and chronocoulometric charge (Section 9.6) shows a non-zero
intercept at t = 0 in the Anson plot, representing the adsorbed charge directly. Second,
quasi-reversible or fully irreversible kinetics: when the standard heterogeneous rate
constant k° is small relative to the timescale of the experiment (fast scan rates, or
sluggish electron transfer), the Butler–Volmer equation's full nonlinear form — not its
small-overpotential linearisation — governs the response, peak separation (ΔEp) exceeds
the reversible 59 mV/n figure and grows with scan rate, and Tafel analysis (fitting the
exponential region well away from equilibrium) becomes the appropriate way to extract
kinetic parameters rather than reading peak positions directly. Recognising these
signatures in real data — rather than assuming every system behaves like the reversible
ferri/ferrocyanide benchmark of Section 13.3 — is a basic and necessary skill for
interpreting results from this or any potentiostat.
""")

h2("1.8 Temperature effects")
body("""
Every equation in this chapter that contains the thermal voltage RT/F (Sections 1.2, 9.3,
9.8) is temperature-dependent: RT/F is approximately 25.7 mV at 25 °C and scales linearly
with absolute temperature. Diffusion coefficients (Sections 1.3, 9.4, 9.6, 18.1, 18.3) are
also temperature-dependent, typically increasing several percent per degree Celsius near
room temperature for small aqueous ions. Because this instrument has no temperature
sensing or compensation of its own, measurements intended for quantitative comparison —
particularly kinetic parameters extracted via Tafel analysis, or diffusion coefficients
extracted via Cottrell/Randles–Ševčík fits — should be made at a controlled, recorded
temperature, and users comparing runs taken on different days should verify ambient
temperature was reasonably consistent before attributing observed differences to the
electrochemistry itself.
""")

h2("1.9 Why controlled-potential instrumentation is necessary")
body("""
A simple battery and resistor could pass current through a cell, but it could not control
the working-electrode potential in the electrochemically meaningful sense described in
Section 1.1, because it has no means of sensing RE and no feedback loop to compensate for
solution resistance and counter-electrode polarisation. Every technique implemented by
this instrument — whether it sweeps potential (CV, LSV), steps it (CA, CC), pulses it
(DPV), perturbs it sinusoidally (EIS, Mott–Schottky), or instead controls current directly
(CP) — depends on the same underlying capability: a fast, accurate, three-electrode
control loop. Chapter 4 derives that loop from the LM324's four amplifiers; Chapter 9
shows how each technique is simply a different time-domain or frequency-domain program
applied to the same loop.
""")

pagebreak()

# ==================================================================
# CHAPTER 2 — SYSTEM ARCHITECTURE
# ==================================================================
h1("Chapter 2 — System Architecture and Design Philosophy")

h2("2.1 Design constraints")
body("""
This design was constrained, by explicit choice, to exactly three active components: an
ESP32 development board, one LM324N quad operational amplifier, and one CJMCU-2662
breakout board. No dedicated DAC, ADC, or analog-switch integrated circuit was permitted.
Every design decision in Chapters 3–7 follows from that constraint, and the constraint's
consequences — resolution, noise, and bandwidth limits — are documented honestly rather
than hidden, in Chapter 17.

The CJMCU-2662 breakout carries an LM2662 switched-capacitor voltage inverter, not an
impedance-analyzer or battery-management chip. Its function in this design is confined to
Chapter 3: producing a −5 V rail from the system's +5 V supply so that the LM324 can run
from a genuine bipolar supply.
""")

h2("2.2 One analog path, eight techniques")
body("""
Rather than build technique-specific hardware, this design implements a single,
general-purpose three-electrode control loop and treats every technique as a firmware
program that drives that loop differently over time. Table 2.1 summarises how each
technique maps onto the same four building blocks: a programmed setpoint waveform, the
analog control loop, digitisation, and post-processing.
""")
table(
    ["Technique", "Loop mode", "Setpoint program", "Post-processing"],
    [
        ["CV / LSV", "Potentiostatic", "Triangular / linear potential ramp", "Plot I vs. E"],
        ["DPV", "Potentiostatic", "Staircase + superimposed pulses", "ΔI = I_pulse − I_base"],
        ["CA", "Potentiostatic", "Single potential step", "I vs. t (Cottrell fit)"],
        ["CC", "Potentiostatic", "Single potential step", "∫I dt → Q vs. t"],
        ["CP", "Galvanostatic", "Constant current setpoint", "E vs. t"],
        ["EIS", "Potentiostatic", "DC bias + swept-frequency sine", "Lock-in → Z′, Z″"],
        ["Mott–Schottky", "Potentiostatic", "Fixed-frequency sine + DC bias sweep", "C from Z″, plot 1/C² vs. E"],
    ],
    widths=[1.1, 1.1, 2.2, 1.8],
)

h2("2.3 Block diagram")
body("""
Figure 2.1 shows the system at the block level. USB 5 V is the instrument's only external
power requirement. It feeds the ESP32's onboard regulator directly, feeds the LM324's
positive rail directly, and feeds the CJMCU-2662, whose output becomes the LM324's
negative rail. The ESP32 communicates with the analog front end over three signal paths —
one DAC output, two ADC inputs — plus two GPIO lines used for mode sensing and negative-
rail enable. The analog front end connects to the electrochemical cell through three
leads: WE, RE, and CE.
""")
image("fig1_block_diagram.png", "Figure 2.1 — System block diagram.")

h2("2.4 Why a bipolar supply instead of a single-supply virtual ground")
body("""
Many low-cost DIY potentiostats run their op-amps from a single supply and synthesise a
"virtual ground" at mid-rail using a buffered resistor divider, so that every stage in
the analog chain is referenced to that virtual node instead of true 0 V. That approach
works, but it means every op-amp output is offset by the virtual-ground voltage, every
downstream stage must account for that offset, and any noise or drift on the virtual-
ground buffer couples into every measurement.

This design avoids that entirely by giving the LM324 a genuine bipolar ±5 V supply, using
the CJMCU-2662 to generate the negative rail (Chapter 3). True circuit ground (0 V) then
serves as the reference for the whole analog chain, exactly as it would in a bench
instrument built from a dual-rail linear supply. The only place a resistive level-shift is
still required is the narrow boundary where the ESP32's unipolar 0–3.3 V DAC and ADC
connect to the bipolar analog signal chain (Chapter 5) — a much smaller and better-
characterised problem than shifting the entire analog chain.
""")

pagebreak()

# ==================================================================
# CHAPTER 3 — POWER SUBSYSTEM
# ==================================================================
h1("Chapter 3 — Power Subsystem: the CJMCU-2662 / LM2662")

h2("3.1 Switched-capacitor voltage conversion")
body("""
The LM2662 is a switched-capacitor ("charge pump") voltage converter. Unlike an inductive
buck or boost converter, it stores and transfers charge using only capacitors and an
internal array of MOSFET switches clocked at a fixed internal oscillator frequency
(nominally in the tens of kilohertz). In its inverting configuration — the configuration
used in this design — a "flying" capacitor is alternately charged to the input voltage and
then flipped in polarity and connected to the output, so that after several switching
cycles the output settles to approximately the negative of the input voltage: VOUT ≈ −VIN.
A larger "reservoir" capacitor on the output holds the inverted voltage steady between
switching cycles and sets the residual output ripple.

Switched-capacitor conversion is attractive for this design for three reasons: it requires
no inductor (smaller footprint, no magnetic radiation to shield against sensitive
picoampere-to-microampere electrochemical current measurements), it is available as a
ready-made breakout board (CJMCU-2662) with the flying and reservoir capacitors already
fitted, and its no-load-to-light-load efficiency is high, which matters for a
battery/USB-powered "portable" instrument where every milliwatt not spent generating −5 V
is a milliwatt available elsewhere or saved as run time.
""")

h2("3.2 Application circuit")
body("""
As used here, the CJMCU-2662 needs only four connections: VIN to the system +5 V rail,
GND to system ground, VOUT feeding the LM324's V− pin (pin 11), and — if the specific
breakout exposes it — a shutdown (SHDN) pin driven from ESP32 GPIO27 (NEGRAIL_EN_PIN) so
that firmware can sequence power-up deterministically. If the breakout in hand does not
expose a shutdown pin, tie the enable/shutdown net directly to VIN so the negative rail is
always active whenever +5 V is present. The on-board flying and reservoir capacitors
(typically 10 µF) are sized by the breakout manufacturer for the LM2662's switching
frequency and require no modification for this application.
""")

h2("3.3 Ripple, loading, and decoupling")
body("""
Switched-capacitor converters produce output ripple at the switching frequency and its
harmonics, and their effective output impedance rises with load current because each
switching cycle only transfers a finite packet of charge. Two practical consequences
follow. First, the −5 V rail should be treated as a "noisy" rail relative to a linear
regulator: a 100 nF ceramic capacitor placed directly at the LM324's V− pin, in addition to
the CJMCU-2662's own output capacitor, suppresses high-frequency switching noise before it
reaches the amplifiers. Second, because the LM324's actual quiescent and output currents
are small (well under 10 mA total across all four amplifiers under normal operation), the
CJMCU-2662 operates well within its light-load regime, where switched-capacitor converters
are most efficient and ripple is smallest — the negative rail's only job is to bias the
op-amps, not to source any significant current into the electrochemical cell itself (all
cell current flows through the +5 V-referenced control loop and returns through CE).
""")

h2("3.4 Power budget")
table(
    ["Rail", "Consumer", "Typical current", "Notes"],
    [
        ["+3.3V (ESP32 internal)", "ESP32 core, Wi-Fi/BT radio", "80–240 mA", "Peaks during Wi-Fi/BT TX; not used by this firmware's core loop but present if enabled"],
        ["+5V", "LM324 (V+)", "~3 mA", "Quiescent + signal current across 4 amplifiers"],
        ["+5V", "CJMCU-2662 VIN", "~2–5 mA", "Light-load switched-capacitor operation"],
        ["−5V", "LM324 (V−)", "~2 mA", "Sourced by CJMCU-2662 VOUT"],
        ["USB 5V total", "System", "~150–300 mA", "Dominated by ESP32; safely within USB 500 mA budget"],
    ],
    widths=[1.6, 1.9, 1.3, 2.4],
)

pagebreak()

# ==================================================================
# CHAPTER 4 — ANALOG FRONT END
# ==================================================================
h1("Chapter 4 — Analog Front End: the Four LM324 Stages")

body("""
The complete analog front end is shown in Figure 4.1 and reproduced here at the
schematic level for reference. Every one of the LM324's four internal op-amps is used
exactly once; there is no spare section. The four stages are described in the order
signal flows through the control loop: the control amplifier (U1A), the reference-
electrode buffer (U1B), the transimpedance amplifier (U1C), and the ADC buffer (U1D).
""")
image("fig2_afe_schematic.png", "Figure 4.1 — Complete analog front-end schematic. "
      "Dashed lines mark the S1 galvanostat feedback path.", width=6.4)

h2("4.1 U1A — the control amplifier")
body("""
U1A is the heart of the instrument. Its non-inverting input is held at the SET node — a
buffered, level-shifted copy of the ESP32's DAC output (Chapter 5) — and its inverting
input is connected, through switch S1, to either the buffered reference-electrode voltage
(potentiostatic mode) or the transimpedance amplifier's output (galvanostatic mode,
Chapter 6). U1A's output drives the counter electrode directly.

Because the feedback path runs through the electrochemical cell itself — CE, through the
electrolyte, to WE, and (in potentiostatic mode) sensed at RE — this is a closed loop with
the cell's own impedance inside it. U1A's output will move to whatever voltage is required
to force its inverting input to match its non-inverting input, subject to the LM324's
output swing limits (roughly V+ − 1.5 V to V− + 0.5 V under light load, i.e.
approximately +3.5 V to −4.5 V on this ±5 V supply — comfortably wider than the
instrument's programmed potential range).

Because this loop includes an electrochemical cell — a nonlinear, often capacitive load —
stability cannot be assumed from the amplifier's open-loop characteristics alone. A small
compensation network (a feedback capacitor of a few tens of picofarads, or a series RC
snubber, placed from U1A's output to its inverting input) is standard practice in
potentiostat design and is recommended if ringing or oscillation is observed with a
particular cell; the exact value depends on cell capacitance and is best tuned
empirically with an oscilloscope on the CE lead during a step response, per the procedure
in Chapter 13.4.
""")

h2("4.2 U1B — reference-electrode buffer")
body("""
U1B is wired as a unity-gain voltage follower: its non-inverting input connects directly
to the reference electrode, and its output is fed back to its own inverting input. Its
purpose is purely one of input impedance. The LM324's input bias current is on the order
of tens of nanoamps, several orders of magnitude smaller than typical Faradaic or charging
currents in the cell, so connecting RE to a follower's high-impedance input draws
negligible current from the reference half-cell and does not polarise it. Without this
buffer, connecting RE directly to U1A's inverting input (which, in a naive design, might
draw bias current comparable to the cell's own signal) would slowly polarise the reference
electrode and drift its potential over the course of a measurement — an error that would
be very difficult to distinguish from genuine electrochemical drift.

U1B's output — a low-impedance copy of the RE potential — fans out to three places: to S1
(for the potentiostatic feedback path), to the R5/R6 level-shift network feeding the ADC
voltage read-back channel (Chapter 5.3), and, implicitly, it is what the control loop
regulates to match the DAC setpoint.
""")

h2("4.3 U1C — the transimpedance amplifier (current-to-voltage converter)")
body("""
U1C converts the cell current into a voltage the ESP32's ADC can read. Its non-inverting
input is tied to true ground; its inverting input connects directly to the working
electrode; and a feedback resistor Rf connects its output back to its inverting input. By
the standard virtual-short property of an op-amp with negative feedback, the inverting
input — and therefore the working electrode itself — is held at 0 V, exactly the "WE held
at virtual ground" condition assumed throughout Chapter 1. All of the cell current that
flows into the WE node must flow through Rf (the op-amp's own input draws negligible
current), so:

Vtia = −I_cell × Rf

This is the single most important equation in the analog design: it is what
readCellCurrent_A() inverts in firmware (Chapter 8), and it is what the CAL wizard
(Chapter 10) calibrates. Rf is the instrument's current-range-setting component: a
socketed or jumper-selectable resistor from 1 kΩ (for microamp-to-milliamp currents, e.g.
electroplating or battery testing) to 1 MΩ (for nanoamp-scale biosensor or corrosion
currents) trades sensitivity against bandwidth and output swing headroom, exactly as in
any transimpedance amplifier design. The default value used throughout this document and
the firmware is 10 kΩ.

U1C's bandwidth and stability are governed by the same principles as any transimpedance
amplifier: the feedback resistor forms a pole with the working electrode's own
double-layer capacitance and any stray capacitance at the summing junction, and for large
Rf values (>100 kΩ) a small feedback capacitor (a few pF, in parallel with Rf) is
recommended to prevent peaking or oscillation, at the cost of some bandwidth. This is the
same phenomenon, and the same fix, described for U1A in Section 4.1.
""")

h2("4.4 U1D — the ADC buffer")
body("""
U1D is the only stage with a genuinely spare purpose in the sense that the front-end
constraint (Chapter 2.1) could in principle have been met without it — except that doing
so would mean feeding the ESP32's ADC pin directly from a resistive divider (R3/R4,
Chapter 5.2), and the ESP32's ADC input has a finite sampling capacitor that draws a small
transient charging current every time a conversion begins. Against a divider built from
10 kΩ resistors, that transient loading is enough to introduce a measurable, current-
dependent error. U1D, wired as a second unity-gain follower, presents the divider's
Thevenin-equivalent output impedance (2.5 kΩ) to a near-zero-impedance op-amp output
instead, and the op-amp's own low output impedance (a few tens of ohms) is what the ADC
actually loads — eliminating the error. This is a standard "ADC driver" application for a
spare op-amp section and is the reason the design uses all four LM324 sections rather than
three plus a bare resistor divider.
""")

h2("4.5 Noise and error budget")
body("""
Three independent noise/error sources dominate the instrument's practical resolution
floor. First, the LM324's own input-referred voltage noise (on the order of tens of
nV/√Hz, integrated over the measurement bandwidth) and input bias current (tens of nA)
contribute directly at U1C's summing junction; against Rf = 10 kΩ, tens of nA of bias
current corresponds to a few hundred microvolts of offset at Vtia — small relative to the
ADC-side quantisation of Section 7.2 but not negligible at the smallest currents this
design can usefully resolve. Second, the level-shift networks of Chapter 5 each add their
own resistor Johnson noise and, more significantly, degrade signal-to-noise by roughly a
factor of two through the 2:1 attenuating summation itself (Section 5.2), which is why
choosing the R1:R2 and R3:R4 ratios (Section 5.2, 17.2) is a genuine trade-off between
compliance range and noise, not a free parameter. Third, and typically dominant in
practice, the ESP32's own ADC noise (Section 7.2) contributes several LSB of code-to-code
scatter even on a perfectly static input; 16x averaging (Section 7.2) reduces this
contribution by roughly a factor of four (a √N improvement) at the cost of acquisition
time (Section 19.3).

Combining these sources in quadrature, the instrument's practical current resolution at
Rf = 10 kΩ is dominated by ADC noise and land in the tens-of-nanoamp to low-microamp range
after averaging — consistent with the Section 18.1 worked example, where a 1.17 µA CV peak
current sits comfortably above this noise floor, while sub-100 nA signals would require
either a larger Rf (at the cost of bandwidth, per Section 4.3) or the ADS1115 upgrade of
Section 17.2.
""")

h2("4.6 Output swing and compliance: a worked example")
body("""
The LM324's output can swing to within roughly 1.5 V of V+ and 0.5 V of V− under light
load (its output stage is not rail-to-rail), giving a usable output range on this design's
±5 V supply of approximately +3.5 V to −4.5 V for U1A's drive to CE. Because U1A's actual
required output equals whatever CE-to-solution-to-WE voltage is needed to sustain the
programmed current through the cell's own impedance (Chapter 1.1), a cell with high
uncompensated resistance or a technique demanding high current can, in principle, drive
U1A into saturation even though the programmed WE-vs-RE potential itself is well within
the SET node's compliance window (Section 5.2). If a technique's reported current or
voltage appears to clip or plateau unexpectedly, checking U1A's output (pin 1) against
this ±3.5 V/−4.5 V swing limit — rather than assuming a purely electrochemical cause — is
a useful first diagnostic step, complementary to the troubleshooting table in Chapter 14.
""")

h2("4.7 Component tolerance sensitivity")
body("""
Because Chapter 5's level-shift networks rely on resistor ratios rather than absolute
values, using resistors from a single reel or reasonably matched batch (even at ordinary
±1% individual tolerance) typically yields ratio matching significantly better than 1%,
which is why the calibration strategy of Section 5.5 — measure the realised slope and
offset once, rather than trust nominal resistor math — is sufficient without requiring
exotic 0.1%-tolerance parts. The one place where absolute (not ratio) accuracy matters
directly is Rf itself (Section 4.3): since Vtia = −I·Rf is used as-is (via the calibrated
iAmpsPerCount constant, Chapter 8.2) to convert ADC counts to physical current, Rf's own
tolerance and any temperature coefficient it carries translate directly, one-to-one, into
current-measurement accuracy, and a precision (1% or better) low-temperature-coefficient
resistor is a worthwhile upgrade specifically at that one position even in an otherwise
ordinary-tolerance build.
""")

h2("4.8 Stage-by-stage summary")
table(
    ["Stage", "LM324 pins", "Configuration", "Function"],
    [
        ["U1A", "1 (out), 2 (−), 3 (+)", "Non-inverting error amplifier, cell in feedback loop", "Drives CE to force loop error to zero"],
        ["U1B", "7 (out), 6 (−), 5 (+)", "Unity-gain voltage follower", "High-Z buffer of RE"],
        ["U1C", "8 (out), 9 (−), 10 (+)", "Transimpedance amplifier, Rf feedback", "WE held at 0 V; I → V conversion"],
        ["U1D", "14 (out), 13 (−), 12 (+)", "Unity-gain voltage follower", "Buffers level-shifted current signal into ADC"],
    ],
    widths=[0.7, 1.7, 2.6, 2.3],
)

pagebreak()

# ==================================================================
# CHAPTER 5 — LEVEL SHIFT & CALIBRATION NETWORKS
# ==================================================================
h1("Chapter 5 — Level-Shift and Calibration Networks")

h2("5.1 The interface problem")
body("""
The ESP32's DAC (GPIO25) produces 0–3.3 V, and its ADC channels read 0–3.3 V. The analog
front end, running from a true bipolar ±5 V supply, needs a bipolar setpoint and produces
a bipolar current signal. Three small resistor networks resolve this boundary, one for the
DAC path (into U1A) and two for the ADC paths (out of U1C via U1D, and out of U1B
directly). None of them require an active amplifier stage of their own — they are
straightforward Thevenin-equivalent voltage summing into a high-impedance op-amp or ADC
input, which is why the LM324's four sections could be fully allocated to the functions in
Chapter 4 rather than being consumed by level-shifting.
""")

h2("5.2 DAC-side level shift (SET node)")
body("""
Two 10 kΩ resistors, R1 and R2, meet at the SET node. R1 connects to the ESP32 DAC output;
R2 connects to the wiper of a 10 kΩ trimmer potentiometer (RV1) wired between the +5 V and
−5 V rails. Because the SET node feeds only a high-impedance op-amp input (U1A pin 3), no
current is drawn from the node itself, and simple Thevenin superposition gives:

Vset ≈ (Vdac + Vtrim) / 2

RV1 lets the trim voltage be set anywhere from −5 V to +5 V, which shifts and centres the
achievable Vset range. With RV1 centred at its nominal midpoint (Vtrim ≈ −1.65 V, chosen so
that Vdac at DAC mid-code produces Vset ≈ 0 V), the resulting compliance window is
approximately ±0.8 V — a modest but usable window for many aqueous redox couples. Because
resistor tolerance and the exact trim setting both affect the realised slope and offset,
this network is treated as a calibrated linear map in firmware rather than assumed to
match its nominal design values exactly; see Chapter 10.

Widening the compliance window is possible by changing the R1:R2 ratio — increasing R2
relative to R1 weights the trim voltage's ±5 V swing more heavily — at the cost of coarser
DAC resolution per volt at the SET node, since the ESP32 DAC's fixed 256 codes are being
mapped onto a wider voltage span.
""")

h2("5.3 ADC-side level shift (current channel)")
body("""
U1C's output, Vtia = −I_cell × Rf, is bipolar and can swing several volts either side of
0 V depending on current magnitude and the selected Rf. Two 10 kΩ resistors, R3 and R4,
form a second Thevenin summing junction: R3 from Vtia, R4 from the ESP32's own +3.3 V
rail, meeting at a node buffered by U1D before reaching GPIO34:

Vadc_i ≈ (Vtia + 3.3) / 2

At zero cell current (Vtia = 0), this places the ADC input at 1.65 V — mid-scale, giving
equal headroom for anodic and cathodic current. A ±3.3 V swing at Vtia — comfortably
larger than the SET node's own compliance window, since Rf can be selected to keep Vtia
within range for the currents actually expected — maps to the ADC's full 0–3.3 V input
range.
""")

h2("5.4 ADC-side level shift (voltage/RE channel)")
body("""
The reference-electrode voltage read-back does not need its own buffer stage — U1B's
output already presents a low source impedance, so a passive divider loading it directly
is acceptable. Two further 10 kΩ resistors, R5 (from RE_buf) and R6 (from +3.3 V), form
the same Thevenin summing junction shape as R3/R4, feeding GPIO35 directly:

Vadc_v ≈ (RE_buf + 3.3) / 2

This channel is what readCellVoltage_V() converts back to a physical cell potential, and
it is the primary measured quantity in chronopotentiometry (Chapter 9.5), where the
control loop regulates current rather than potential.
""")

h2("5.5 Calibration as the design's tolerance strategy")
body("""
Every network in this chapter uses nominally-matched 10 kΩ resistors and depends on ratio
accuracy, not absolute accuracy — a favourable property, since resistor ratio matching
from a single reel or batch is typically far better than each resistor's own absolute
tolerance. Nonetheless, ±1% resistors, RV1's exact wiper position, and the ESP32 DAC's own
integral nonlinearity all mean the realised slope and offset of every network will differ
slightly from its nominal design value. Rather than requiring exotic component tolerances
to hit an exact target, this design treats every level-shift network as a two-point
calibrated linear map (slope and offset), measured once per physical board by the CAL
wizard (Chapter 10) and stored in the ESP32's non-volatile flash. This is the same
engineering strategy used in most low-cost instrumentation: hold the topology simple and
correct, and let a one-time calibration step absorb component-level variation.
""")

pagebreak()

# ==================================================================
# CHAPTER 6 — MODE SWITCHING
# ==================================================================
h1("Chapter 6 — Mode Switching: Potentiostat vs. Galvanostat")

h2("6.1 Why chronopotentiometry needs a different feedback path")
body("""
Every technique except chronopotentiometry (CP) is potentiostatic: the instrument
programs a potential and measures the resulting current. CP is the odd one out — it
programs a constant current and measures the resulting potential over time, a
galvanostatic technique. The control loop described in Chapter 4 must therefore be
reconfigurable: in potentiostatic mode it must force RE to track the DAC setpoint; in
galvanostatic mode it must instead force the cell current to track the DAC setpoint.
""")

h2("6.2 Reusing the existing current signal instead of adding hardware")
body("""
A conventional galvanostat design adds a current-sense resistor in series with the
counter electrode and a difference amplifier to read the voltage across it — effectively
a second transimpedance stage. This design's three-active-part constraint (Chapter 2.1)
rules out adding another amplifier stage, but it does not need one: U1C already produces
Vtia = −I_cell × Rf, a signal exactly proportional to cell current (Chapter 4.3). Feeding
U1A's inverting input from Vtia instead of from RE_buf turns the same control loop, with
the same amplifier, into a current-regulating loop with no additional components beyond a
switch.

In galvanostatic mode, firmware programs the SET node to −Iset × Rf (see setIset() in
Chapter 8.2) instead of a potential — using exactly the same DAC and exactly the same
level-shift network described in Chapter 5.2 — and the control loop forces Vtia to match
that setpoint, which by definition means I_cell = Iset.
""")

h2("6.3 S1: the mode-select switch")
body("""
S1 is a manual double-pole double-throw (DPDT) toggle switch — a passive mechanical part,
consistent with the no-additional-ICs constraint. One pole routes the signal reaching
U1A's inverting input between RE_buf (potentiostat position) and Vtia (galvanostat
position). The second pole simultaneously connects MODE_SENSE_PIN (ESP32 GPIO14,
configured INPUT_PULLDOWN) to +3.3 V in the galvanostat position and leaves it floating
(pulled low) in the potentiostat position, so firmware can read S1's physical position
electronically and refuse to run a technique in the wrong mode — see requireMode() in
Chapter 8.2 and the per-technique mode requirements in Table 9.1.

Because Rf and U1C are always in the signal path regardless of S1's position, no
additional switching of the current-measurement path is required: U1C continues to report
cell current in both modes, and in potentiostatic mode this reading is the technique's
primary output, while in galvanostatic mode it is simply the (now fixed, by definition)
loop variable, and RE_buf becomes the technique's primary output instead.
""")

pagebreak()

# ==================================================================
# CHAPTER 7 — ESP32 DIGITAL SUBSYSTEM
# ==================================================================
h1("Chapter 7 — ESP32 Digital Subsystem")

h2("7.1 DAC characteristics")
body("""
The ESP32 provides two 8-bit DAC channels on GPIO25 and GPIO26; this design uses GPIO25
only. Eight bits gives 256 discrete output codes across the DAC's 0–3.3 V range, or
roughly 12.9 mV per least-significant bit (LSB) at the DAC pin itself. After the
level-shift network of Chapter 5.2 (a 2:1 attenuating summation), each DAC LSB corresponds
to roughly 6.5 mV at the SET node — the fundamental potential (or, in galvanostatic mode,
current-equivalent) resolution of the instrument. This is coarse by the standards of a
bench potentiostat (which typically resolve well under 1 mV), and it is the single
largest contributor to the "teaching/demonstration grade, not publication grade" caveat
that recurs through this manual. Section 17.1 quantifies the improvement available from an
external DAC.
""")

h2("7.2 ADC characteristics")
body("""
The ESP32's SAR ADC is nominally 12-bit (4096 codes) across its selected attenuation
range; this design uses the 11 dB attenuation setting, giving an approximate 0–3.3 V full-
scale input range on GPIO34 (ADC_I_PIN) and GPIO35 (ADC_V_PIN) — both ADC1 channels,
chosen specifically because ADC2 shares hardware with the Wi-Fi radio and is unreliable
whenever Wi-Fi is active. In practice, the ESP32's ADC exhibits non-linearity near both
rails and several LSB of code-to-code noise even on a static input, which is why
readAdcAvg() (Chapter 8.2) averages 16 consecutive samples before use — a simple but
effective noise-reduction measure at the cost of proportionally longer per-point
acquisition time, which matters most for the EIS lock-in's per-sample timing budget
(Chapter 7.4).
""")

h2("7.3 GPIO map")
table(
    ["Pin", "Direction", "Firmware name", "Function"],
    [
        ["GPIO25", "Analog out (DAC1)", "DAC_PIN", "Drives SET node"],
        ["GPIO34", "Analog in (ADC1_CH6)", "ADC_I_PIN", "Current read-back (input-only pin)"],
        ["GPIO35", "Analog in (ADC1_CH7)", "ADC_V_PIN", "Voltage read-back (input-only pin)"],
        ["GPIO14", "Digital in", "MODE_SENSE_PIN", "S1 position sense, INPUT_PULLDOWN"],
        ["GPIO27", "Digital out", "NEGRAIL_EN_PIN", "CJMCU-2662 shutdown/enable"],
    ],
    widths=[1.1, 1.7, 1.9, 2.6],
)

h2("7.4 Timing budget and the lock-in ceiling")
body("""
Every dacWrite() and analogRead() call on the ESP32 Arduino core costs on the order of a
few to several tens of microseconds, dominated by peripheral register access and, for the
ADC, the SAR conversion itself multiplied by the 16x averaging in Section 7.2. The
software lock-in amplifier used for EIS and Mott–Schottky (Chapter 9.7) must update the
DAC and sample both ADC channels once per point on the excitation sine wave, with enough
points per cycle (this firmware defaults to 10–20) to reconstruct the waveform reliably.
With a practical floor of roughly 200 µs per point once averaging and function-call
overhead are accounted for, the achievable excitation frequency is bounded by:

f_max ≈ 1 / (points_per_cycle × dt_floor) ≈ 1 / (10 × 200 µs) ≈ 500 Hz

in the worst case, rising toward the low kilohertz range for lower point-per-cycle counts
at the cost of waveform fidelity. This is the origin of the "reliable to roughly 1 kHz"
figure quoted throughout this manual for EIS and Mott–Schottky, and it is a direct,
quantifiable consequence of driving the lock-in through bit-banged dacWrite()/
analogRead() calls rather than a DMA-driven I2S or dedicated impedance-analyzer
peripheral.
""")

pagebreak()

# ==================================================================
# CHAPTER 8 — FIRMWARE ARCHITECTURE
# ==================================================================
h1("Chapter 8 — Firmware Architecture")

h2("8.1 Design goals")
body("""
The firmware (Appendix A) is a single Arduino sketch, by design: one file that a user can
open, flash, and understand without navigating a multi-file library. It is organised into
four layers, from the hardware boundary upward: low-level helpers that convert between
physical units and DAC/ADC codes; one function per electrochemical technique; a shared
software lock-in amplifier used by the two frequency-domain techniques; and a serial
command parser that dispatches user input to the appropriate technique function. A
calibration wizard and NVS-backed persistence layer sit alongside these, used at setup
time and on demand.
""")

h2("8.2 Low-level helpers")
body("""
setEwe(volts) converts a desired working-electrode potential into a DAC code using the
calibrated linear map from Chapter 5.5 (dacSlope, dacOffset) and writes it. setIset(amps)
performs the equivalent conversion for galvanostatic mode, computing the Vtia target
(−Iset × Rf) that the control loop must be driven to reproduce, then reusing the same DAC
write path. readCellCurrent_A() and readCellVoltage_V() perform the inverse operation on
the two ADC channels, applying the 16-sample averaging of Section 7.2 before converting
counts to physical units via the corresponding calibrated slope/offset pair.
inGalvanostatMode() reads MODE_SENSE_PIN directly; requireMode() wraps it with a
technique-name-aware guard that every technique function calls before running, printing an
error and aborting if S1 is in the wrong position (Table 9.1 lists each technique's
required mode).
""")

h2("8.3 Technique functions")
body("""
Each technique — runCV(), runLSV(), runDPV(), runCA(), runCP(), runCC(), runEIS(),
runMottSchottky() — is a self-contained function that validates its required mode, prints
a CSV header line prefixed with '#', executes its programmed setpoint sequence while
sampling and streaming data, and prints a terminating '#END' line (or '#ABORTED' if the
user sends 'x' mid-run). Streaming output line-by-line, rather than buffering the whole
run in RAM, means a run can be arbitrarily long — bounded only by wall-clock time and the
receiving terminal's storage — without exhausting the ESP32's limited SRAM, and it lets a
host-side script begin plotting or logging before the run finishes.
""")

h2("8.4 The shared software lock-in amplifier")
body("""
measureImpedance() is called by both runEIS() and runMottSchottky() and is the only place
in the firmware that performs frequency-domain measurement. For a given excitation
frequency, DC bias, and AC amplitude, it walks through one or more full excitation cycles,
at each point computing the instantaneous sine/cosine reference values, writing the
corresponding excitation voltage to the DAC, sampling both current and voltage, and
accumulating four running sums (I·sin, I·cos, V·sin, V·cos) used to extract the in-phase
and quadrature Fourier components of the current response relative to the known-phase
excitation. Dividing the voltage phasor by the current phasor (complex division) yields
the complex impedance Z = Z′ + jZ″ at that frequency — the same real/imaginary pair used
throughout Chapter 1.4's Randles-circuit discussion and Chapter 9.7–9.8's technique
descriptions.
""")

h2("8.5 Calibration persistence")
body("""
Calibration constants (Chapter 5.5, Chapter 10) are stored using the ESP32 Arduino core's
Preferences library, a thin wrapper over the on-chip non-volatile storage (NVS) partition
in flash. loadCalibration() reads all six constants at boot, falling back to the design's
nominal defaults if no calibration has yet been saved; saveCalibration() is called once at
the end of the CAL wizard. Using NVS rather than, e.g., re-running calibration every boot,
means the instrument remembers its calibration across power cycles and firmware
re-flashes (NVS survives a normal sketch upload; it does not survive a full flash erase).
""")

h2("8.6 Serial command protocol")
body("""
All interaction happens over the USB-serial connection at 115200 baud. Commands are plain
ASCII lines, comma-separated, case-insensitive (the parser upper-cases each line before
matching). HELP (or a bare '?') prints the command menu; CAL runs the calibration wizard;
each technique has a documented command syntax (Table 9.1 and Appendix C). This design
choice — a human-typeable text protocol rather than a binary one — trades a small amount
of transfer efficiency for the ability to drive the instrument from a plain terminal
emulator with no host-side software at all, while remaining trivially parseable by a
Python or MATLAB script for automated data collection.
""")

pagebreak()

# ==================================================================
# CHAPTER 9 — TECHNIQUES
# ==================================================================
h1("Chapter 9 — Electrochemical Techniques: Theory and Implementation")

body("""
This chapter describes each of the eight techniques in turn: the electrochemical
principle it interrogates, the setpoint program the firmware applies to the control loop
of Chapter 4, the serial command that invokes it, and guidance on choosing parameters and
interpreting the resulting data. Table 9.1 is a consolidated quick reference; the sections
that follow expand on each row.
""")
table(
    ["#", "Technique", "Mode", "Command"],
    [
        ["9.1", "Cyclic Voltammetry (CV)", "Potentiostat", "CV,Estart,Ev1,Ev2,Eend,scanRate,stepE,cycles"],
        ["9.2", "Linear Sweep Voltammetry (LSV)", "Potentiostat", "LSV,Estart,Eend,scanRate,stepE"],
        ["9.3", "Differential Pulse Voltammetry (DPV)", "Potentiostat", "DPV,Estart,Eend,stepE,pulseAmp,pulseWidth_ms,period_ms"],
        ["9.4", "Chronoamperometry (CA)", "Potentiostat", "CA,Estep,duration_s,sampleInterval_ms"],
        ["9.5", "Chronopotentiometry (CP)", "Galvanostat", "CP,Iset_A,duration_s,sampleInterval_ms"],
        ["9.6", "Chronocoulometry (CC)", "Potentiostat", "CC,Estep,duration_s,sampleInterval_ms"],
        ["9.7", "Electrochemical Impedance Spectroscopy (EIS)", "Potentiostat", "EIS,fStart_Hz,fEnd_Hz,numPoints,Edc,Eac"],
        ["9.8", "Mott–Schottky", "Potentiostat", "MSK,Estart,Eend,stepE,freq_Hz,Eac"],
    ],
    widths=[0.5, 2.6, 1.3, 3.3],
)

h2("9.1 Cyclic Voltammetry (CV)")
body("""
Cyclic voltammetry is the workhorse technique of electroanalytical chemistry: the working-
electrode potential is swept linearly from a starting potential to a first vertex, reversed
and swept to a second vertex (optionally through further cycles), producing a plot of
current against potential — the voltammogram — whose shape encodes the thermodynamics
(peak positions, related to formal potential E°′) and kinetics (peak currents, peak
separation, and their scan-rate dependence) of the electrode reaction. Figure 9.1 shows the
idealised excitation waveform and the resulting voltammogram for a reversible one-electron
couple.
""")
image("fig3_cv_waveform.png", "Figure 9.1 — CV excitation (potential vs. time, left) and "
      "the resulting cyclic voltammogram (current vs. potential, right) for a reversible "
      "redox couple, showing the anodic peak on the forward sweep and the cathodic peak on "
      "the reverse sweep.")
body("""
runCV() implements the sweep as a staircase approximation — the standard practice for
digitally-controlled instruments, since a true continuous ramp is not physically
realisable from a DAC. The step size (stepE) and the delay between steps are chosen so
that stepE / delay reproduces the requested scanRate in volts per second; smaller steps
better approximate a continuous sweep at the cost of proportionally more DAC updates and
ADC reads per cycle. For a reversible couple, the Randles–Ševčík equation predicts that
peak current scales with the square root of scan rate — a useful diagnostic: sweeping at
several scan rates and plotting peak current against √(scan rate) should yield a straight
line through the origin for a diffusion-controlled reaction, while deviation from linearity
suggests adsorption or a kinetic limitation.

Typical parameters for an aqueous ferri/ferrocyanide test couple (Chapter 13.2) at this
instrument's compliance window (Chapter 5.2) might be Estart = −0.2 V, Ev1 = +0.4 V,
Ev2 = −0.2 V, Eend = −0.2 V, scanRate = 0.05 V/s, stepE = 0.005 V, cycles = 2.
""")

h2("9.2 Linear Sweep Voltammetry (LSV)")
body("""
LSV is CV's single-direction sibling: a linear potential ramp from Estart to Eend with no
reversal. runLSV() shares its staircase-generation logic with runCV() (indeed, one leg of
a CV sweep is exactly an LSV sweep) but omits the vertex/cycle bookkeeping. LSV is the
technique of choice when only the forward voltammetric wave is of interest — for example,
polarography-style analysis, corrosion Tafel-region scans, or any measurement where
reversing the sweep would itself perturb the system (e.g. by stripping a deposited film).
""")

h2("9.3 Differential Pulse Voltammetry (DPV)")
body("""
DPV improves on CV's sensitivity and resolution by rejecting the non-Faradaic charging
current that otherwise forms a sloping, scan-rate-dependent background under every
voltammetric peak. Instead of a plain staircase, the excitation is a staircase with a
small pulse (pulseAmp) superimposed near the end of each step (Figure 9.2). Current is
sampled twice per step: once just before the pulse (the "base" current, dominated by
whatever slowly-varying background remains at that potential) and once just before the
pulse ends (the "pulse" current, which includes both the base current and the Faradaic
response to the additional pulseAmp perturbation). Because the double-layer charging
current decays quickly (with a time constant set by Rs·Cdl) while the Faradaic response
persists longer, subtracting the two — ΔI = I_pulse − I_base, as computed directly in
runDPV() — cancels most of the charging-current background and leaves a peak-shaped
response centred near the redox couple's formal potential, typically with better
sensitivity and resolution than a comparable CV scan.
""")
image("fig6_dpv_waveform.png", "Figure 9.2 — DPV excitation waveform: a base staircase "
      "with a pulse of amplitude pulseAmp superimposed near the end of each step. Current "
      "is sampled at the two marked points; their difference is the reported signal.")
body("""
Peak height in DPV depends on pulseAmp, pulse width, and the base step period in ways
that are well documented in the analytical chemistry literature; as a starting point,
pulseAmp in the 25–50 mV range, pulseWidth_ms around 50 ms, and period_ms around 200–500 ms
are reasonable for a first characterisation scan, to be refined once a peak is located.
""")
image("fig8_dpv_peak.png", "Figure 9.3 — Idealised DPV response: the background-"
      "subtracted signal ΔI forms a peak centred near the redox couple's formal "
      "potential, with width related to the number of electrons transferred.", width=5.0)

h2("9.4 Chronoamperometry (CA)")
body("""
Chronoamperometry steps the working-electrode potential instantaneously from an initial
(often open-circuit or non-Faradaic) value to Estep, and records current as a function of
time thereafter. For a simple, diffusion-controlled reaction at a planar electrode with no
prior surface coverage, the response follows the Cottrell equation (Chapter 1.3):

i(t) = nFAC √(D / (πt))

runCA() applies the step via a single setEwe(Estep) call and then samples current at
sampleInterval_ms intervals for duration_s, streaming each (t, I) pair. Because the
current decays as t^(−1/2), most of the diagnostic information is concentrated in the
first fraction of a second to a few seconds after the step for typical small-molecule
diffusion coefficients (D ~ 10⁻⁵ cm²/s) and centimetre-scale electrodes; sampleInterval_ms
should be chosen short enough to resolve this early decay (a few milliseconds to tens of
milliseconds) rather than uniformly across the whole run. Chronoamperometry is also the
basis of amperometric biosensing (measuring a steady-state current at a fixed potential
after the initial transient has decayed) and of pulsed/step-based battery and
electrodeposition characterisation.
""")
image("fig7_ca_cc_curve.png", "Figure 9.4 — CA current decay (left) and the "
      "corresponding CC charge growth for the same diffusion-controlled step (right); "
      "the CC intercept at t=0 estimates any adsorbed charge (Section 1.7).", width=6.2)

h2("9.5 Chronopotentiometry (CP)")
body("""
Chronopotentiometry is the galvanostatic counterpart to chronoamperometry: a constant
current is forced through the cell (Chapter 6) and the resulting working-electrode
potential is recorded over time. As the electroactive species near the electrode is
depleted by the imposed current, the potential must shift to sustain that current — and
when the surface concentration approaches zero, the potential rises (or falls) sharply,
defining a transition time τ related to the Sand equation. CP is widely used in battery
and supercapacitor characterisation (constant-current charge/discharge cycling), in
corrosion studies, and in electrodeposition process control where a fixed deposition
current, rather than a fixed potential, is the process variable of interest.

runCP() requires S1 to be in the galvanostat position (Chapter 6.3, enforced by
requireMode(true, "CP")) and calls setIset(Iset_A) once before sampling
readCellVoltage_V() at sampleInterval_ms intervals for duration_s. At the end of the run,
or on abort, the current setpoint is returned to zero.
""")

h2("9.6 Chronocoulometry (CC)")
body("""
Chronocoulometry applies the same potential-step excitation as chronoamperometry but
reports the time-integral of current — charge, Q(t) = ∫I dt — rather than current itself.
Integrating suppresses high-frequency current noise (an integral is inherently a
low-pass operation) and, for a diffusion-controlled process following the Cottrell
equation, produces a charge that grows as √t (the Anson equation), whose slope carries
the same diffusion-coefficient and concentration information as the Cottrell current decay
but is often easier to extract accurately from noisy data because integration averages out
measurement noise. Chronocoulometry is also the standard technique for quantifying charge
associated with adsorbed (rather than diffusing) electroactive species, which appears as a
constant offset (intercept) in the Q vs. √t plot rather than contributing to its slope.

runCC() reuses the potential-step logic of runCA() but accumulates charge using
trapezoidal integration of successive current samples (Q += 0.5·(I + I_prev)·Δt), and
streams (t, I, Q) triples so that both the raw current and the integrated charge are
available for post-processing.
""")

h2("9.7 Electrochemical Impedance Spectroscopy (EIS)")
body("""
Where the preceding techniques operate in the time domain, EIS operates in the frequency
domain: a small sinusoidal potential perturbation (amplitude Eac, typically 5–10 mV to
stay within the linear, Butler–Volmer-approximated regime) is superimposed on a DC bias
Edc, at each of a series of frequencies from fStart_Hz to fEnd_Hz, and the resulting
current response is analysed to extract the complex impedance Z(f) = Z′(f) + jZ″(f) at
each frequency — the same quantity discussed in the Randles-circuit context of Chapter
1.4. runEIS() sweeps frequency logarithmically from high to low (standard practice, since
higher frequencies settle and average faster, letting the instrument "warm into" the
measurement before spending more time at each low-frequency point) and calls
measureImpedance() (Chapter 8.4) at each point, printing frequency, Z′, Z″, magnitude, and
phase.

The resulting spectrum is conventionally visualised as a Nyquist plot (−Z″ vs. Z′, Figure
1.2) or as Bode plots (|Z| and phase vs. log frequency). Chapter 7.4 quantifies this
implementation's practical frequency ceiling (roughly 1 kHz) — adequate for many
corrosion-rate, battery-impedance, and electrode-characterisation applications, where the
features of interest (charge-transfer semicircles, Warburg diffusion tails) typically
occur from millihertz to a few kilohertz, but not for the higher-frequency (kHz–MHz)
solution-resistance and cable/fixture characterisation sometimes performed on dedicated
impedance analyzers.
""")

h2("9.8 Mott–Schottky Analysis")
body("""
Mott–Schottky analysis is a specialised application of impedance measurement to
semiconductor/electrolyte junctions (metal-oxide photoelectrodes, passive films on
corroding metals, and similar systems that form a space-charge layer at the interface).
Rather than sweeping frequency, a single fixed frequency (typically in the 100 Hz – 10 kHz
range, chosen to lie in a region where the measured capacitance is frequency-independent
for the sample under test) is used while the DC bias is stepped across a range, and at
each bias point the interfacial capacitance is extracted from the imaginary part of the
impedance:

C = −1 / (2πf·Z″)

runMottSchottky() calls measureImpedance() at the fixed frequency for each DC bias step
from Estart to Eend, computes C from Z″ (valid on the capacitive branch, Z″ < 0), and
reports 1/C² alongside it. The Mott–Schottky equation predicts that 1/C² varies linearly
with applied potential for an ideal semiconductor space-charge layer:

1/C² = (2 / (e·ε·ε0·Nd)) · (E − Efb − kT/e)

so that a linear regression of 1/C² against E — performed off-instrument, in a
spreadsheet or analysis script, using the streamed (E, 1/C²) data — yields the flat-band
potential Efb from the x-intercept and the semiconductor doping density Nd from the
slope, two of the most commonly reported figures of merit for photoelectrode and
passive-film characterisation.
""")

h2("9.9 Technique selection guide")
body("""
Table 9.2 collects a "which technique first" heuristic for a handful of common
investigative goals, cross-referenced to the relevant sections above.
""")
table(
    ["Investigative goal", "Start with", "Then consider"],
    [
        ["Identify an unknown redox-active species", "CV (9.1)", "DPV (9.3) for lower detection limits"],
        ["Quantify a known analyte's concentration", "CA (9.4) calibration curve", "DPV (9.3) if CA sensitivity is insufficient"],
        ["Diffusion coefficient / electrode area product", "CA (9.4), Cottrell fit", "CC (9.6), Anson fit, for a noise-robust cross-check"],
        ["Battery/supercapacitor charge-discharge behaviour", "CP (9.5)", "EIS (9.7) at fixed state of charge"],
        ["Coating or passive-film condition", "EIS (9.7) at open-circuit potential", "LSV (9.2) to locate breakdown potential"],
        ["Semiconductor photoelectrode doping/flat-band potential", "Mott-Schottky (9.8)", "EIS (9.7) at the identified flat-band potential for further characterisation"],
        ["Adsorbed vs. diffusing species", "CC (9.6), inspect Anson intercept", "CV (9.1) scan-rate dependence (Section 1.7)"],
    ],
    widths=[2.2, 1.9, 2.4],
)

pagebreak()

# ==================================================================
# CHAPTER 10 — CALIBRATION PROCEDURE
# ==================================================================
h1("Chapter 10 — Calibration Procedure")

h2("10.1 When to calibrate")
body("""
Calibrate a freshly assembled board before its first measurement, and again whenever any
of the following change: the feedback resistor Rf, any of resistors R1–R6, the trimmer
potentiometer RV1's position, or the LM324 itself is replaced. Calibration constants are
stored in flash (Chapter 8.5) and persist across power cycles and firmware re-flashes, so
routine day-to-day use does not require re-calibration.
""")

h2("10.2 Equipment needed")
bullets([
    "A digital multimeter capable of resolving millivolts on its DC voltage range",
    "A short wire or clip lead to short WE, RE, and CE together",
    "A USB-serial terminal (the Arduino IDE Serial Monitor, or any terminal emulator, at 115200 baud)",
])

h2("10.3 Step-by-step procedure")
numbered([
    "Power the board and open a serial terminal at 115200 baud. Confirm the startup banner and HELP menu appear.",
    "Disconnect WE, RE, and CE from any cell.",
    "Send the command CAL and press enter.",
    "The wizard sets the DAC to code 0 and prompts for the measured SET-node voltage. Probe the SET node (the junction of R1, R2, and U1A pin 3) with the multimeter and type the measured value.",
    "The wizard sets the DAC to code 255 and repeats the prompt. Measure and enter the value.",
    "The wizard prompts you to short WE, RE, and CE together (simulating zero cell impedance, hence zero current and zero cell voltage) and press enter; it then samples both ADC channels automatically to establish the zero-current and zero-voltage baselines.",
    "The wizard prompts for the installed Rf value in ohms; enter the value of the resistor actually fitted at U1C's feedback position.",
    "The wizard computes and displays the resulting calibration constants, then saves them to flash. Record the displayed values in the worksheet in Appendix D for your records.",
    "Remove the WE-RE-CE short and reconnect the electrodes to a test cell before running any technique.",
])

h2("10.4 Verifying calibration")
body("""
After calibrating, a simple check is to run a short chronoamperometry step (CA) at Estep =
0 V with the electrodes still shorted: the reported current should read close to zero
(within the ADC noise floor discussed in Chapter 7.2, typically a few LSB). A second check
— confirming the SET node itself, not just the calibration wizard's arithmetic — is to
send a CA command at a known non-zero Estep and independently verify with the multimeter
that the SET node reads the expected calibrated voltage.
""")

h2("10.5 Calibration constants reference")
table(
    ["Constant", "Units", "Meaning"],
    [
        ["dacSlope", "V / DAC code", "SET-node volts per DAC LSB"],
        ["dacOffset", "V", "SET-node voltage at DAC code 0"],
        ["iZeroCounts", "ADC counts", "ADC_I reading at zero cell current"],
        ["iAmpsPerCount", "A / count", "Current represented by one ADC_I LSB"],
        ["vZeroCounts", "ADC counts", "ADC_V reading at zero cell voltage"],
        ["vVoltsPerCount", "V / count", "Voltage represented by one ADC_V LSB"],
    ],
    widths=[1.6, 1.6, 3.4],
)

pagebreak()

# ==================================================================
# CHAPTER 11 — PCB LAYOUT & GROUNDING
# ==================================================================
h1("Chapter 11 — PCB Layout and Grounding Guidelines")

h2("11.1 Why layout matters more here than in typical digital designs")
body("""
This instrument measures currents that, depending on the selected Rf and application, may
range from nanoamps to milliamps. At the nanoamp end, a single millivolt of ground bounce
or a picofarad of unintended stray coupling between a digital switching net and the U1C
summing junction can be a significant fraction of the measured signal. Careful layout is
not an aesthetic concern here; it is part of the instrument's effective resolution.
""")

h2("11.2 Ground topology")
body("""
Use a single, unbroken ground plane or ground pour beneath the analog section, and treat
the ESP32's digital ground, the LM324's ground reference, and the CJMCU-2662's ground pin
as one node — do not attempt to separate "digital" and "analog" grounds with a ferrite
bead or resistor on this design, since the level-shift networks of Chapter 5 assume a
truly common reference. Where a single-point star ground is desired for the most sensitive
current measurements, that point should be at U1C's non-inverting input (pin 10, tied to
true ground) rather than at the power entry connector, since that is the node whose
potential the entire current measurement is referenced against.
""")

h2("11.3 Sensitive-node routing")
bullets([
    "Route the WE trace (U1C pin 9) as short as possible, and where practical guard it with a grounded copper pour on both sides — this is the highest-impedance, most sensitive node in the whole board.",
    "Keep the WE trace and the SET node trace (Chapter 5.2) away from the ESP32's DAC/ADC pins' own PCB traces where those cross digital or switching-supply areas, and away from the CJMCU-2662 and its flying-capacitor nodes, which switch at the LM2662's internal oscillator frequency.",
    "Place the Rf feedback resistor physically close to U1C, minimising the loop area between pins 8 and 9.",
    "Route RE and CE leads to their electrode connectors directly from U1B's input and U1A's output respectively, avoiding unnecessary vias or long parallel runs alongside other signal traces.",
    "Place all decoupling capacitors (Chapter 3.3) immediately adjacent to the LM324's supply pins, not shared at a distance with other rails.",
])

h2("11.4 Shielding the cell leads")
body("""
Because WE, RE, and CE leads run outside the enclosure to the electrochemical cell, they
are the design's most exposed pickup path for mains hum, RF interference, and triboelectric
noise from cable movement. Shielded, twisted-pair or coaxial leads — with the shield tied
to circuit ground at the instrument end only, to avoid ground loops — are recommended for
any measurement below microamp-scale current, and are effectively mandatory for
EIS/Mott–Schottky work, where the small-signal AC perturbation is easily swamped by
picked-up interference at mains frequency and its harmonics.
""")

h2("11.5 Assembly and bring-up checklist")
body("""
The following sequence catches the majority of first-build issues before they reach the
calibration or validation stages of Chapters 10 and 13.
""")
numbered([
    "Populate and inspect the board with no ICs socketed (or with the LM324 and ESP32 module removed, if not socketed): check for solder bridges, especially between adjacent LM324 pins and around the fine-pitch level-shift resistor networks.",
    "Apply +5V only (LM324 and CJMCU-2662 not yet installed) and verify the ESP32 boots and enumerates over USB.",
    "Install the CJMCU-2662 alone, apply power, and verify VOUT reads approximately -5V (within the module's specified tolerance) before installing the LM324.",
    "Install the LM324 and verify quiescent supply current is in the range given in Table 3.1 -- a current draw far outside this range usually indicates a solder bridge or reversed supply connection and should be resolved before proceeding.",
    "With no cell connected, run the CAL wizard (Chapter 10) and confirm the reported dacSlope/dacOffset are physically plausible (roughly consistent with the nominal values in Section 5.2) before trusting them.",
    "Run the dummy-cell CV and CA checks (Section 13.2) and the step-response check (Section 13.4) before connecting any real electrochemical cell.",
    "Only after all of the above pass, connect a real three-electrode cell and proceed to the redox-couple benchmark (Section 13.3).",
])

pagebreak()

# ==================================================================
# CHAPTER 12 — ENCLOSURE & PORTABILITY
# ==================================================================
h1("Chapter 12 — Enclosure and Portability Considerations")

body("""
"Portable" in this design refers to the instrument's electrical simplicity — single USB
cable operation, no bench power supply, no external instrumentation — rather than to
battery operation, which this build's three-active-part constraint (Chapter 2.1)
deliberately does not include (Chapter 17.1 notes the straightforward path to adding a
battery and charge-management IC if desired).

A small enclosure (credit-card to paperback-book sized is typical for a board built to
this design) should provide: a cutout or panel connector for the USB cable, three
panel-mount or flying-lead connectors for WE/RE/CE (banana jacks or standard
electrochemistry pin connectors are common choices), access to S1's toggle lever, and
either a cutout for RV1's calibration trim screw or the expectation that the enclosure is
opened for the infrequent recalibration described in Chapter 10.1. Because the analog
front end is sensitive to stray capacitive and inductive coupling (Chapter 11), a metal or
metallised enclosure — grounded to the circuit ground plane at a single point — is
preferable to plain plastic where EIS or low-current measurements are a priority, though
plastic is entirely adequate for CV/LSV/DPV/CA/CP/CC use at typical microamp-to-milliamp
current levels.
""")

pagebreak()

# ==================================================================
# CHAPTER 13 — TESTING & VALIDATION
# ==================================================================
h1("Chapter 13 — Testing and Validation Procedures")

h2("13.1 Purpose")
body("""
Before trusting the instrument on an unknown sample, validate it against reference systems
whose expected behaviour is well characterised in the literature. This chapter describes
three validation stages: a passive dummy-cell check that isolates the electronics from any
electrochemistry, a standard redox-couple voltammetry check, and a step-response check for
control-loop stability.
""")

h2("13.2 Dummy-cell electronic validation")
body("""
Before connecting a real electrochemical cell, validate the analog front end and firmware
against a simple resistor "dummy cell": a single resistor (for example 10 kΩ) connected
between WE and CE, with RE tied directly to CE (or to WE, for a trivial zero-current
check). This dummy cell has a completely predictable, purely resistive response with no
Faradaic or capacitive behaviour, so any technique run against it becomes a direct test of
the electronics and firmware rather than of electrochemistry.

Running CV against a resistive dummy cell should produce a straight diagonal line (I = E /
R_dummy) rather than the peak-shaped voltammogram of Figure 9.1 — a curved or
peak-containing response indicates a control-loop or calibration problem, not a real
electrochemical feature. Running CA against the same dummy cell should produce a current
that steps instantly to Estep / R_dummy and stays flat (no Cottrell decay, since there is
no diffusing species) — useful for measuring the loop's actual step-response settling
time (Section 13.4) independent of any real cell's own capacitance.
""")

h2("13.3 Standard redox-couple benchmark")
body("""
Once the dummy-cell check passes, validate against a well-characterised aqueous redox
couple — potassium ferricyanide/ferrocyanide (K3[Fe(CN)6] / K4[Fe(CN)6], typically 1–5 mM
in 0.1–1 M KCl or KNO3 supporting electrolyte) is the standard textbook choice, with a
formal potential near +0.2 V to +0.25 V vs. Ag/AgCl and well-documented, reversible,
one-electron CV behaviour. A CV scan per the parameters suggested in Section 9.1 should
show clearly resolved anodic and cathodic peaks with a peak separation (ΔEp) approaching
the ~59 mV/n expected for an electrochemically reversible couple at slow scan rates —
though this instrument's DAC resolution (Chapter 7.1) will tend to broaden the apparent
peak separation somewhat compared to a laboratory-grade potentiostat, which is itself a
useful, quantifiable characterisation of this build's practical resolution limit.
""")

h2("13.4 Step-response and stability check")
body("""
With an oscilloscope probe on the CE lead (or, less precisely, by observing ringing
artefacts in a CA current trace), apply a CA potential step against the dummy cell of
Section 13.2 and observe the CE waveform's settling behaviour. A well-compensated loop
settles monotonically or with light, quickly-damped ringing within a few hundred
microseconds to a few milliseconds, depending on Rf and cell capacitance. Sustained
oscillation or a slow-decaying ring indicates the loop needs the compensation capacitor
discussed in Section 4.1 (across U1A) or Section 4.3 (across Rf at U1C) — start with a
small value (10–22 pF) and increase only as far as needed to eliminate the oscillation,
since excess compensation capacitance unnecessarily reduces bandwidth.
""")

h2("13.5 EIS validation against a Randles dummy cell")
body("""
A resistor-capacitor dummy cell built to the Randles topology of Figure 1.1 (for example
Rs = 100 Ω, Rct = 10 kΩ, Cdl = 100 nF, omitting Zw for simplicity) provides a known-good
EIS target: the resulting Nyquist plot should show a semicircle of diameter ≈ Rct
beginning near Z′ = Rs, with a characteristic frequency f_c = 1/(2π·Rct·Cdl) at the
semicircle's apex. Comparing the measured f_c and semicircle diameter against the
component values used to build the dummy cell is a direct, quantitative check of the EIS
lock-in implementation described in Chapter 8.4.
""")

h2("13.6 Long-term drift check")
body("""
Because the SET-node and read-back level-shift networks (Chapter 5) depend on RV1's trim
position and on component temperature coefficients, it is good practice to periodically
re-run the dummy-cell CA check of Section 13.2 (which, on a purely resistive load, should
return a stable, unchanging current for a fixed potential step) over a period of hours to
characterise the instrument's own drift independent of any real cell. A well-built board
should show current and voltage read-back stable to within a few ADC LSB (Chapter 7.2)
over a typical multi-hour measurement session at stable ambient temperature; drift beyond
this suggests either a thermal issue (a component running warm near the LM324 or
CJMCU-2662) or a marginal solder joint at one of the level-shift resistors, and should be
resolved, and CAL re-run, before relying on data from long unattended runs.
""")

h2("13.7 Data logging and export workflow")
body("""
For interactive use, the Arduino IDE's built-in Serial Monitor or Serial Plotter is
sufficient to run a technique and watch results in real time, but neither captures data
to a file automatically. Appendix G provides a minimal host-side Python script that
opens the serial port, issues a command, and writes the streamed CSV to a timestamped
file until the technique's '#END' terminator is seen (Chapter 8.3) — this is the
recommended workflow for any run whose data will be kept, re-plotted, or analysed
further, since re-typing or copy-pasting from a terminal window is both slow and
error-prone for anything beyond a handful of points.
""")

pagebreak()

# ==================================================================
# CHAPTER 14 — TROUBLESHOOTING
# ==================================================================
h1("Chapter 14 — Troubleshooting Guide")

body("Work through Table 14.1 top to bottom; later entries assume earlier, more basic "
     "causes have already been ruled out.")

table(
    ["Symptom", "Likely cause", "Suggested fix"],
    [
        ["No serial output at boot", "Wrong baud rate, or ESP32 not resetting", "Confirm terminal is set to 115200 baud; press the ESP32's reset button"],
        ["HELP prints but every technique reports a mode error", "S1 in the wrong position for the requested technique", "Check S1 against Table 9.1; confirm MODE_SENSE_PIN wiring to the switch's second pole"],
        ["Current reads a large, non-zero value with WE-RE-CE shorted", "Calibration not run, or iZeroCounts stale after hardware change", "Re-run CAL (Chapter 10)"],
        ["Current reading is noisy / jumps between runs", "Unshielded cell leads, ground loop, or nearby switching noise", "Use shielded/twisted leads (Chapter 11.4); verify single-point grounding; increase ADC_AVG_N"],
        ["CE voltage rings or oscillates on a potential step", "Insufficient loop compensation for the connected cell's capacitance", "Add/increase U1A or U1C compensation capacitor (Section 13.4)"],
        ["CV/LSV shows a straight line instead of peaks on a known redox couple", "Working electrode not making contact, or reference electrode fault", "Verify electrode connections; check RE half-cell condition; confirm with dummy-cell test (13.2) first"],
        ["EIS results are noisy or inconsistent above a few hundred hertz", "Bit-banged lock-in frequency ceiling reached (Chapter 7.4)", "Reduce fEnd_Hz; average multiple runs; consider the external-hardware upgrade path (Chapter 17.1)"],
        ["DAC setpoint doesn't reach the intended potential", "SET-node compliance window too narrow for the requested E (Chapter 5.2)", "Adjust RV1 and/or the R1:R2 ratio; re-run CAL afterward"],
        ["CP won't hold a stable current", "Wrong mode (check S1), or Iset exceeds what the compliance window can sustain at the cell's actual impedance", "Verify S1 = galvanostat; reduce Iset or check cell/electrode condition"],
        ["Board resets or browns out when Wi-Fi/BT is used", "USB supply cannot source ESP32's radio current peaks (Chapter 3.4) simultaneously with the analog load", "Use a higher-current USB source; disable Wi-Fi/BT in firmware if not required"],
        ["−5V rail reads 0 V or near 0 V", "NEGRAIL_EN_PIN not driving the CJMCU-2662 enable pin, or the module's shutdown pin wired backward", "Confirm GPIO27 wiring and polarity; tie the module's enable pin directly high as a bypass test"],
    ],
    widths=[1.9, 2.3, 2.3],
)

pagebreak()

# ==================================================================
# CHAPTER 15 — SAFETY
# ==================================================================
h1("Chapter 15 — Safety Considerations")

h2("15.1 Electrical safety")
body("""
This instrument operates entirely from USB-derived low voltages (5 V, ±5 V, 3.3 V) and
presents no mains-voltage or high-energy hazard by itself. Standard low-voltage
electronics practice applies: assemble and probe the board with the USB cable
disconnected where practical, avoid shorting the ±5 V rails together or to ground with
metal tools, and use a USB source (computer port, certified USB power adapter, or
powered hub) rated for at least the current budget in Table 3.1.
""")

h2("15.2 Chemical safety")
body("""
The instrument itself poses no chemical hazard, but the electrochemical cells,
electrolytes, and electroactive species it is used to characterise may. Follow standard
laboratory chemical-safety practice for whatever system is under test: consult the safety
data sheet for every reagent in use, wear appropriate personal protective equipment (at
minimum, safety glasses and gloves rated for the chemicals in use), work in a
fume hood where volatile or hazardous species are involved, and dispose of spent
electrolyte and electrode materials according to local regulations. Potassium
ferricyanide/ferrocyanide, the benchmark couple suggested in Section 13.3, is a mild
irritant and should be handled with the same basic precautions as any laboratory reagent;
it is not appropriate to mix with strong acids, under which conditions it can liberate
toxic hydrogen cyanide gas.
""")

h2("15.3 Cell and electrode handling")
body("""
Reference electrodes (Ag/AgCl, calomel) typically contain their own internal filling
solution and, in the case of calomel electrodes, mercury or mercury compounds; handle,
store, and dispose of them per the manufacturer's instructions. Counter and working
electrodes made from noble metals (platinum, gold) or glassy carbon present no chemical
hazard themselves but should be cleaned per standard electrochemistry practice (mechanical
polishing, electrochemical cycling, or solvent rinse as appropriate to the electrode
material) between uses to avoid cross-contaminating subsequent measurements.
""")

pagebreak()

# ==================================================================
# CHAPTER 16 — BILL OF MATERIALS
# ==================================================================
h1("Chapter 16 — Bill of Materials and Cost Estimate")

body("""
Table 16.1 reproduces and extends the bill of materials from the companion schematic
document, with approximate unit costs in USD as of this document's revision date; actual
prices vary by supplier, quantity, and region, and should be re-checked before ordering.
""")

table(
    ["Ref", "Part", "Qty", "Approx. unit cost", "Notes"],
    [
        ["—", "ESP32 dev board", "1", "$4–10", "Any variant exposing GPIO25/34/35/14/27"],
        ["U1", "LM324N", "1", "$0.30–0.60", "DIP-14 or SOIC-14"],
        ["—", "CJMCU-2662 (LM2662)", "1", "$1–3", "Switched-capacitor inverter breakout"],
        ["Rf", "Socketed/jumper-selectable resistor", "1", "$0.05", "10 kΩ default; range 1 kΩ–1 MΩ"],
        ["R1–R6", "10 kΩ 1% film resistor", "6", "$0.02", "Level-shift networks"],
        ["RV1", "10 kΩ multi-turn trimpot", "1", "$0.30", "SET-node offset trim"],
        ["C1", "100 nF ceramic capacitor", "1", "$0.02", "SET-node filter"],
        ["S1", "DPDT toggle switch", "1", "$0.50–1.50", "Mode select"],
        ["—", "100 nF ceramic capacitors", "4", "$0.02 ea.", "Decoupling at LM324 supply pins"],
        ["—", "10 µF electrolytic/tantalum capacitor", "1", "$0.10", "Bulk decoupling, ±5V rail"],
        ["—", "3-electrode cell leads (WE/RE/CE)", "1 set", "$3–8", "Shielded twisted pair or coax recommended"],
        ["—", "DIP-14 IC socket (optional)", "1", "$0.20", "Recommended for easy LM324 replacement during bring-up"],
        ["—", "Small enclosure", "1", "$3–15", "See Chapter 12"],
    ],
    widths=[0.6, 2.2, 0.5, 1.4, 2.3],
)
body("""
Excluding the enclosure and cell leads, the active/passive component cost for a single
board is on the order of a few US dollars — the design's cost is dominated overwhelmingly
by the ESP32 module, which is unsurprising given it also supplies the instrument's
processing, connectivity, and USB interface.
""")

pagebreak()

# ==================================================================
# CHAPTER 17 — LIMITATIONS & UPGRADE PATH
# ==================================================================
h1("Chapter 17 — Known Limitations and Upgrade Path")

h2("17.1 Summary of limitations")
body("""
This design accepts four principal limitations in exchange for its minimal, three-active-
part parts count:
""")
bullets([
    "DAC resolution: 8-bit native ESP32 DAC, giving roughly 6.5 mV per LSB at the SET node under the default level-shift network (Chapter 7.1) — coarse relative to a laboratory potentiostat's typical sub-millivolt resolution.",
    "ADC noise and non-linearity: the ESP32's SAR ADC carries several LSB of noise and is non-linear near its input rails (Chapter 7.2); 16x averaging mitigates but does not eliminate this.",
    "EIS/Mott–Schottky bandwidth: the bit-banged software lock-in is reliable only to roughly 1 kHz (Chapter 7.4), well short of the kHz–MHz range covered by dedicated impedance-analyzer front ends.",
    "Manual mode switching: potentiostat/galvanostat selection (Chapter 6.3) requires physically operating S1, rather than being software-selectable.",
])

h2("17.2 Upgrade path")
body("""
Each limitation in Section 17.1 maps to a specific, well-isolated hardware addition,
because the firmware already separates physical-unit conversion (setEwe(), setIset(),
readCellCurrent_A(), readCellVoltage_V() — Chapter 8.2) from the technique logic that
calls those functions. Replacing the underlying DAC/ADC implementation inside those four
functions is sufficient to upgrade the instrument's resolution without touching any
technique function.
""")
table(
    ["Addition", "Interface", "Benefit", "Firmware change required"],
    [
        ["MCP4725", "I²C DAC, 12-bit", "16x finer potential/current-setpoint resolution", "Replace dacWrite() call inside setEwe()/setIset()"],
        ["ADS1115", "I²C ADC, 16-bit, PGA", "~16x finer current/voltage resolution, lower noise, programmable gain per current range", "Replace analogRead() calls inside readAdcAvg()"],
        ["CD4066", "Quad bilateral analog switch", "Electronic (GPIO-controlled) potentiostat/galvanostat switching, removing the manual S1 toggle", "Drive the switch's control pin from a GPIO instead of relying on S1's physical position"],
        ["Dedicated impedance-analyzer front end (e.g. AD5940-class device)", "SPI", "Wideband (kHz–MHz) EIS with hardware DDS excitation and synchronous demodulation", "Replace measureImpedance() entirely with device-specific register-level driver code"],
    ],
    widths=[1.8, 1.4, 2.4, 1.9],
)
body("""
None of these additions require redesigning the four LM324 stages of Chapter 4 — they
extend the digital side of the instrument while leaving the analog control loop, the
level-shift networks, and the mode-switching logic architecturally unchanged.
""")

pagebreak()

# ==================================================================
# CHAPTER 18 — WORKED NUMERICAL EXAMPLES
# ==================================================================
h1("Chapter 18 — Worked Numerical Examples")
body("""
This chapter works through representative numbers for each technique, using the design's
own default component values (Rf = 10 kΩ, 8-bit DAC, the level-shift networks of Chapter
5) so that a builder can sanity-check their own board's readings against realistic
expectations before trusting a novel sample.
""")

h2("18.1 CV — estimating peak current with the Randles–Ševčík equation")
body("""
For a reversible couple at 25 °C, the Randles–Ševčík equation predicts the peak current:

ip = (2.69 × 10^5) · n^(3/2) · A · D^(1/2) · C · v^(1/2)

Taking a 1 mM ferricyanide solution (C = 1×10⁻⁶ mol/cm³), a 3 mm diameter disc electrode
(A ≈ 0.0707 cm²), D ≈ 7.6×10⁻⁶ cm²/s, n = 1, and a scan rate v = 0.05 V/s:

ip ≈ (2.69×10^5) × 1 × 0.0707 × (7.6×10⁻⁶)^0.5 × (1×10⁻⁶) × (0.05)^0.5
   ≈ (2.69×10^5) × 0.0707 × 2.757×10⁻³ × 1×10⁻⁶ × 0.2236
   ≈ 1.17×10⁻⁶ A  (≈ 1.17 µA)

At Rf = 10 kΩ, this corresponds to a transimpedance output swing of only Vtia = ip × Rf ≈
11.7 mV — well within the ADC's resolvable range (Chapter 7.2) but small enough that
16-sample averaging (Section 7.2) meaningfully improves the signal-to-noise ratio. A
builder seeing peak currents far smaller than this estimate on the same test solution
should suspect electrode fouling, poor electrical contact, or a miscalibrated Rf value
before suspecting the reagent itself.
""")

h2("18.2 DPV — expected peak height relative to CV")
body("""
For a reversible system, differential pulse voltammetry's peak current is approximately
related to the pulse amplitude ΔE by:

ΔIp ≈ (nFAC/ (πt)^0.5 √D) × [ (1−σ) / (1+σ) ],  σ = exp(nFΔE / 2RT)

For a 50 mV pulse amplitude at 25 °C and n = 1, σ ≈ exp(50/51.4) ≈ 2.71, giving (1−σ)/(1+σ)
≈ −0.46 — i.e., roughly half the theoretical maximum attainable peak height, consistent
with the common practical guidance (Section 9.3) that pulse amplitudes in the 25–50 mV
range balance peak height against peak broadening.
""")

h2("18.3 CA — Cottrell-predicted current at 1 second")
body("""
Using the same 1 mM, D = 7.6×10⁻⁶ cm²/s system as Section 18.1, the Cottrell equation
predicts, one second after a potential step onto the diffusion-limited plateau:

i(1 s) = nFAC √(D/(π·1)) ≈ (96485)(0.0707)(1×10⁻⁶)√(7.6×10⁻⁶/π)
        ≈ 6.82×10⁻³ × 1.556×10⁻³ ≈ 1.06×10⁻⁵ A  (≈ 10.6 µA)

falling to roughly 3.4 µA by t = 10 s as the t^(−1/2) decay proceeds — a factor-of-√10
decrease, illustrating why CA parameter selection (Section 9.4) emphasises fine time
resolution early in the transient.
""")

h2("18.4 CC — expected charge growth")
body("""
Integrating the Section 18.3 current analytically via the Anson equation gives:

Q(t) = 2nFAC√(Dt/π)

At t = 1 s, Q ≈ 2 × 1.06×10⁻⁵ × 1 ≈ 2.1×10⁻⁵ C for this system (the factor-of-two relative
to the instantaneous Cottrell current at the same time is a general feature of the
Cottrell/Anson relationship for a diffusion-limited step), growing as √t thereafter —
useful as a sanity check on the trapezoidal-integration output of runCC() (Chapter 9.6).
""")

h2("18.5 EIS — reading a Randles semicircle")
body("""
For the Section 13.5 dummy cell (Rs = 100 Ω, Rct = 10 kΩ, Cdl = 100 nF), the characteristic
frequency at the semicircle apex is:

fc = 1 / (2π·Rct·Cdl) = 1 / (2π × 10,000 × 1×10⁻⁷) ≈ 159 Hz

well within this implementation's practical bandwidth (Chapter 7.4). A measured apex
frequency significantly different from 159 Hz on this specific dummy cell indicates either
a component-value error in the dummy cell itself or a systematic timing error in the
lock-in implementation, and is a useful implementation regression test to re-run after any
firmware change to measureImpedance().
""")

h2("18.6 Mott–Schottky — extracting flat-band potential from example data")
table(
    ["E (V vs. RE)", "Z'' (Ω)", "C (F)", "1/C² (F⁻²)"],
    [
        ["-0.30", "-15,900", "1.00e-7", "1.00e14"],
        ["-0.20", "-12,700", "1.25e-7", "6.40e13"],
        ["-0.10", "-9,500", "1.68e-7", "3.54e13"],
        ["0.00", "-6,400", "2.49e-7", "1.61e13"],
        ["0.10", "-3,200", "4.97e-7", "4.05e12"],
    ],
    widths=[1.5, 1.3, 1.3, 1.5],
)
body("""
Plotting 1/C² against E for the example data above and fitting a line over the linear
region (here, roughly −0.3 V to 0.0 V) yields a slope and x-intercept; per Section 9.8's
Mott–Schottky equation, the x-intercept approximates the flat-band potential (here, by
construction of this illustrative example, close to +0.13 V) once the small kT/e
correction term is subtracted, and the slope is inversely proportional to the donor
density Nd. This regression step is performed off-instrument (a spreadsheet or short
analysis script), consistent with the streaming-CSV, minimal-onboard-processing philosophy
described in Chapter 8.3.
""")

pagebreak()

# ==================================================================
# CHAPTER 19 — FIRMWARE CUSTOMIZATION GUIDE
# ==================================================================
h1("Chapter 19 — Firmware Customization Guide")

h2("19.1 Adding a ninth technique")
body("""
The firmware's structure (Chapter 8) was deliberately kept uniform so that adding a new
technique means writing one new function and one new dispatch case, without touching any
existing technique. As a worked illustration, consider adding square-wave voltammetry
(SWV) — a technique that, like DPV, superimposes a pulse on a staircase, but alternates the
pulse direction every step and reports the difference between the forward and reverse
half-cycle currents. Because this is structurally so close to the existing runDPV()
function, it can be implemented as a close variant:
""")
code_block(
"""void runSWV(float Estart, float Eend, float stepE, float swAmp,
            float freq_Hz) {
  if (!requireMode(false, "SWV")) return;
  Serial.println(F("#SWV E_V,Ifwd_A,Irev_A,dI_A"));
  unsigned long halfPeriod_ms = (unsigned long)(500.0f / freq_Hz);
  int dir = (Eend >= Estart) ? 1 : -1;
  for (float E = Estart; (dir > 0) ? (E <= Eend) : (E >= Eend); E += dir * stepE) {
    setEwe(E + swAmp);              // forward pulse
    delay(halfPeriod_ms);
    float Ifwd = readCellCurrent_A();
    setEwe(E - swAmp);              // reverse pulse
    delay(halfPeriod_ms);
    float Irev = readCellCurrent_A();
    float dI = Ifwd - Irev;
    Serial.print(E, 4); Serial.print(',');
    Serial.print(Ifwd, 9); Serial.print(',');
    Serial.print(Irev, 9); Serial.print(',');
    Serial.println(dI, 9);
    if (userAbort()) { Serial.println(F("#ABORTED")); return; }
  }
  setEwe(0);
  Serial.println(F("#END"));
}"""
)
body("""
Adding the corresponding dispatch line to handleLine() —
`else if (cmd == "SWV" && n >= 5) { runSWV(args[0], args[1], args[2], args[3], args[4]); }`
— and a HELP line completes the addition. No change to Chapters 4–7's hardware, to any
other technique function, or to the calibration or mode-switching logic is required,
because the new function reuses the same setEwe()/readCellCurrent_A() abstraction every
other technique already relies on.
""")

h2("19.2 Adjusting the current range in firmware")
body("""
Changing the physical Rf resistor (Chapter 4.3) changes the current-to-voltage
transimpedance gain, and must be followed by re-running CAL (Chapter 10) so that
iAmpsPerCount is recomputed for the new Rf — the wizard already prompts for Rf directly and
requires no code changes. A firmware-only current-range change (for a fixed Rf) is not
meaningful, since the range is set entirely by the analog Rf value; multi-range operation
would require a switched or relay-selected Rf network, noted as a possible hardware
extension in Chapter 17.2.
""")

h2("19.3 Adjusting ADC averaging and timing trade-offs")
body("""
ADC_AVG_N (Chapter 7.2) trades acquisition time for noise reduction: doubling it
approximately halves the contribution of uncorrelated ADC noise (a √N improvement typical
of averaging) at the cost of doubling the time spent per current or voltage reading. For
time-domain techniques (CA, CP, CC) this simply lengthens the effective sample period and
should be kept well under the requested sampleInterval_ms. For the EIS/Mott–Schottky
lock-in (Chapter 8.4), increasing ADC_AVG_N directly reduces the achievable excitation
frequency ceiling discussed in Chapter 7.4, so the two parameters should be tuned together
for a given application: prioritise ADC_AVG_N for low-frequency, low-current work, and
reduce it (potentially to 1, disabling averaging) when pushing toward the 1 kHz frequency
ceiling.
""")

pagebreak()

# ==================================================================
# CHAPTER 20 — COMPARISON WITH COMMERCIAL POTENTIOSTATS
# ==================================================================
h1("Chapter 20 — Comparison with Commercial Potentiostats")
body("""
Table 20.1 situates this design against two classes of commercial instrument: low-cost
USB "student" potentiostats (typically built around a precision DAC/ADC and a dedicated
potentiostat IC or discrete op-amp front end, priced roughly $150–500), and mid-range
research potentiostats (precision multi-range transimpedance stages, hardware lock-in or
DDS-based EIS, priced roughly $3,000–15,000). The comparison is intended to calibrate
expectations, not to claim equivalence — this design's explicit goal (Chapter 2.1) was
minimum parts count, not competing on specification with purpose-built instruments.
""")
table(
    ["Attribute", "This design", "Low-cost USB potentiostat", "Mid-range research potentiostat"],
    [
        ["Potential resolution", "~6.5 mV (8-bit DAC, default level shift)", "~0.1-1 mV (12-16 bit DAC)", "<0.1 mV (16-24 bit DAC)"],
        ["Current ranges", "Single, resistor-selected Rf", "Multiple, switched, 6-9 decades", "Multiple, switched, 9+ decades, auto-ranging"],
        ["EIS bandwidth", "~1 Hz - 1 kHz (software lock-in)", "1 mHz - 100 kHz (hardware lock-in/DDS)", "10 µHz - 1 MHz+ (dedicated impedance analyzer)"],
        ["Techniques", "CV, LSV, DPV, CA, CP, CC, EIS, Mott-Schottky", "Typically CV, LSV, CA, CP, some DPV/SWV", "Full technique suite plus custom scripting"],
        ["Mode switching", "Manual DPDT toggle", "Software-selected", "Software-selected, often simultaneous multi-channel"],
        ["Interface", "USB-serial, plain-text commands", "USB, vendor software/API", "USB/Ethernet/GPIB, full vendor software suite"],
        ["Approx. cost (electronics only)", "$10-20", "$150-500", "$3,000-15,000+"],
    ],
    widths=[1.5, 1.9, 1.9, 1.9],
)
body("""
The comparison highlights where this design is well suited — teaching, method
demonstration, low-stakes field or classroom use, and as a starting point for further
hardware development — and where it is not: any application requiring multi-decade
current auto-ranging, wideband EIS, or traceable measurement accuracy should use
commercial instrumentation or the upgraded hardware path of Chapter 17.2.
""")

pagebreak()

# ==================================================================
# CHAPTER 21 — FREQUENTLY ASKED QUESTIONS
# ==================================================================
h1("Chapter 21 — Frequently Asked Questions")

faqs = [
 ("Can I run this instrument from a battery instead of USB?",
  "Yes, electrically — the design only requires a stable +5V source and draws modest "
  "current (Chapter 3.4). The three-active-part constraint (Chapter 2.1) excludes a "
  "battery/charger IC from this revision, but any USB power bank, or a separate "
  "battery-plus-boost-converter stage feeding the same +5V rail, works without any "
  "change to the LM324, CJMCU-2662, or firmware."),
 ("Why not just use the ESP32's ADC2 pins instead of ADC1?",
  "ADC2 shares hardware with the Wi-Fi radio and becomes unreliable whenever Wi-Fi is "
  "active (Chapter 7.2). Since the firmware's serial protocol does not require Wi-Fi, "
  "using ADC1-only channels (GPIO34, GPIO35) keeps the option open to enable Wi-Fi-based "
  "data logging later without an ADC conflict."),
 ("Can the two modes (potentiostat/galvanostat) be run simultaneously?",
  "No — S1 selects one feedback path at a time (Chapter 6.3), and the control loop can "
  "only regulate one variable (potential or current) at once, which is a fundamental "
  "property of a single-loop potentiostat/galvanostat, not merely a limitation of this "
  "particular implementation."),
 ("Why does DPV subtract two current samples instead of just reporting the pulse current?",
  "The subtraction (Section 9.3) is what rejects the non-Faradaic charging-current "
  "background; reporting the raw pulse current alone would reproduce a background-laden "
  "signal much closer to an ordinary staircase voltammogram, losing DPV's principal "
  "sensitivity advantage."),
 ("What happens if I run a technique with the wrong electrode connected to WE vs. CE?",
  "The control loop does not know which physical electrode is connected where — it only "
  "knows the SET node, RE, and the TIA. Swapping WE and CE inverts the sign of the "
  "measured current and can push the control loop toward its supply rails trying to "
  "satisfy an unreachable feedback condition; always verify electrode connections against "
  "Appendix B before a run, and prefer the dummy-cell check (Chapter 13.2) after any "
  "rewiring."),
 ("Is the −5V rail dangerous or does it damage the ESP32?",
  "No — the −5V rail is confined entirely to the LM324's V− pin and the CJMCU-2662's "
  "output; it never connects to any ESP32 pin. The ESP32 only ever sees signals within "
  "its own 0-3.3V range, by design of the level-shift networks in Chapter 5."),
 ("Can I use a different quad op-amp instead of the LM324N?",
  "Many pin-compatible quad op-amps will work, and some (e.g. parts with lower input "
  "bias current or wider bandwidth) will improve on the LM324's performance in Sections "
  "4.1-4.4, at correspondingly higher cost. The LM324's specific advantages for this "
  "design are its very low cost, wide availability, and tolerance of the supply range "
  "used here; any replacement should be re-checked against the LM324's output-swing and "
  "bias-current assumptions made throughout Chapter 4."),
 ("Why is DPV listed as requiring the potentiostat position, not a separate mode?",
  "DPV, like CV, LSV, CA, CC, EIS and Mott-Schottky, controls potential and measures "
  "current — it is potentiostatic in the sense of Chapter 6.1 regardless of its pulsed "
  "waveform, so it uses the same feedback path as those techniques."),
 ("How long does a typical EIS sweep take?",
  "Dominated by the number of frequency points and the settling/averaging cycles per "
  "point (Chapter 8.4); a 20-point log sweep from 1 kHz to 1 Hz with the firmware's "
  "default cycles-per-point settings typically completes in well under a minute, with "
  "low-frequency points taking proportionally longer since each must wait through more "
  "wall-clock time to complete the same number of excitation cycles."),
 ("Can I log data directly to an SD card or Wi-Fi instead of the serial monitor?",
  "Yes — because every technique function streams through Serial.print() calls "
  "concentrated in a handful of locations (Chapter 8.3), redirecting or duplicating that "
  "output to an SD card (via the SD library) or a Wi-Fi connection (via a TCP client or "
  "MQTT publish) is a localized firmware change that does not affect the analog design or "
  "any other technique."),
 ("Why does the firmware refuse to run some techniques until I run CAL?",
  "It doesn't refuse outright, but every technique relies on setEwe()/setIset() and the "
  "read-back functions (Chapter 8.2), which use the calibration constants of Chapter 5.5. "
  "Running before CAL simply means those constants are still at their uncalibrated "
  "defaults, so reported potentials and currents will be approximate at best — CAL is "
  "strongly recommended, not mechanically enforced, before the first real measurement."),
 ("What happens if I disconnect the cell mid-run?",
  "The control loop (Chapter 4.1) will drive U1A's output toward its supply rail trying "
  "to satisfy an open-circuit feedback condition it cannot reach; no damage results at "
  "this design's voltage/current levels, but the resulting data for that run should be "
  "discarded. Sending 'x' to abort (Chapter 8.6) before disconnecting is good practice."),
 ("Can this instrument perform bulk electrolysis (preparative-scale electrolysis)?",
  "Not usefully — bulk electrolysis is normally run at a fixed potential for extended "
  "periods with a much larger counter electrode and stirred cell to convert a significant "
  "fraction of the bulk analyte, and its practical current demands typically exceed what "
  "this design's LM324-based control loop and modest supply rails (Chapter 3.4) are sized "
  "for. CA (Section 9.4) can run indefinitely in principle, but treat any extended, "
  "high-current use as outside this design's intended envelope."),
 ("Why 10 kOhm as the default level-shift resistor value throughout Chapter 5?",
  "10 kOhm balances several competing concerns: it is large enough that it does not "
  "meaningfully load the op-amp outputs driving each divider (Section 4.4), small enough "
  "that ESP32 ADC input leakage and sampling-capacitor loading remain manageable "
  "(Section 7.2), and a common, cheap, widely available 1%-tolerance value -- there is "
  "nothing uniquely optimal about 10 kOhm specifically, and Section 17.2's upgrade "
  "discussion notes where changing these ratios trades range against resolution."),
 ("Is the firmware's serial protocol safe to script from a lab automation system?",
  "Yes in the sense that it is a simple, deterministic text protocol (Chapter 8.6) with "
  "an explicit terminator line, but note it has no authentication or command validation "
  "beyond argument-count checks (Chapter 8.6) and no protection against two programs "
  "opening the same serial port simultaneously -- treat it the same as any other "
  "unauthenticated serial instrument in an automation pipeline."),
]
for q, a in faqs:
    h3(q)
    body(a)

pagebreak()

# ==================================================================
# CHAPTER 22 — DATA INTERPRETATION, UNCERTAINTY AND REPORTING
# ==================================================================
h1("Chapter 22 — Data Interpretation, Uncertainty, and Reporting")

h2("22.1 Replication and repeatability")
body("""
No single run from this — or any — instrument should be treated as a definitive result.
Electrode surfaces change between runs (adsorption, minor fouling, polishing state),
solution composition drifts slightly with evaporation or oxygen ingress, and the
instrument's own noise floor (Chapter 4.5) contributes run-to-run scatter. Standard
practice is to record at least three replicate runs under nominally identical conditions
before reporting a peak current, peak potential, transition time, or impedance parameter,
and to report either the standard deviation or the range across replicates alongside the
mean value. Because this instrument streams every point of every run (Chapter 8.3),
replicate runs cost only time, not additional hardware, and are the single most effective
way to distinguish a genuine electrochemical feature from an artefact of instrumental
noise or a one-off surface condition.
""")

h2("22.2 Propagating instrumental uncertainty into derived quantities")
body("""
Several of the worked examples in Chapter 18 derive a physical quantity (diffusion
coefficient, doping density, flat-band potential) from a linear or square-root fit to
measured data. The uncertainty in such a derived quantity depends on both the scatter in
the underlying measurements (Section 22.1) and the instrument's own resolution limits
(Chapter 4.5, Chapter 7.1–7.2). As a concrete example, the DAC's ~6.5 mV step size at the
SET node (Section 7.1) sets a floor on how precisely a peak potential (Section 9.1) or a
Mott–Schottky x-intercept (Section 9.8, 18.6) can be located — reporting such a value to a
precision finer than this floor (for example, "peak at 0.234 V" rather than "peak at 0.23
± 0.01 V") overstates the instrument's actual capability and should be avoided in any
written report or publication that uses data from this build.
""")

h2("22.3 Recommended reporting practice")
bullets([
    "State the instrument configuration used: Rf value, calibration date, S1 mode, and firmware revision (Appendix, Revision History).",
    "State the electrode materials, geometric area (or an explicit note that area was not independently verified), and any pre-treatment (polishing, cycling) applied.",
    "State supporting electrolyte composition and concentration (Section 1.5), and nominal temperature (Section 1.8).",
    "Report derived quantities with an uncertainty consistent with Section 22.2, not with spurious extra digits from the ADC's raw count resolution.",
    "Where a technique's compliance window (Chapter 5.2) constrained the achievable potential or current range, state that explicitly rather than leaving a reader to assume the scan covered the intended range unconstrained.",
])

pagebreak()

# ==================================================================
# CHAPTER 23 — STANDARDS AND REGULATORY CONTEXT
# ==================================================================
h1("Chapter 23 — Standards and Regulatory Context")

body("""
This instrument is a design/educational build, not a certified or traceable measurement
instrument, and this chapter is provided for context and orientation only — it does not
claim or imply compliance with any of the standards named below. Readers intending to use
electrochemical impedance or voltammetric data for regulatory, safety-critical, or
publication purposes involving traceable measurement accuracy should consult the relevant
standard directly and, where required, use calibrated commercial instrumentation.
""")

h2("23.1 Corrosion and impedance measurement standards")
body("""
ASTM G3 and ASTM G59 describe standard practices for conventions applicable to
electrochemical corrosion testing and potentiodynamic polarisation measurements
respectively, including sign conventions and electrode preparation guidance broadly
consistent with the three-electrode arrangement described in Chapter 1.1. ASTM G106
describes verification of linear polarisation resistance measurements. ISO and IEC also
publish EIS-adjacent standards in the battery and corrosion domains; where this
instrument's ~1 kHz software-lock-in bandwidth ceiling (Chapter 7.4) falls short of a
standard's specified frequency range, that standard's procedure cannot be fully
reproduced on this build without the hardware upgrade path of Chapter 17.2.
""")

h2("23.2 Battery testing conventions")
body("""
Battery characterisation commonly follows manufacturer or standards-body test protocols
(for example, IEC 61960 for portable lithium cells) that specify charge/discharge current
rates in terms of a cell's rated capacity (a "C-rate"), rest periods, and cut-off voltage
criteria. Chronopotentiometry (Section 9.5) is the technique most directly applicable to
this style of testing on this instrument, and its current setpoint should be chosen from
the cell's rated capacity and the desired C-rate rather than from an arbitrary round
number, if results are intended to be comparable with literature or datasheet figures
quoted at a specific C-rate.
""")

h2("23.3 Laboratory quality practices")
body("""
Independent of any specific standard, general good-practice laboratory conventions —
documented calibration records (Appendix D), dated and version-controlled firmware
(Revision History), and the replication practice of Section 22.1 — materially improve the
credibility and reproducibility of results from any instrument, including a self-built one
such as this design, and are recommended regardless of whether a specific external
standard applies to a given project.
""")

pagebreak()

# ==================================================================
# CHAPTER 24 — CASE STUDIES
# ==================================================================
h1("Chapter 24 — Illustrative Case Studies")
body("""
The three short case studies below illustrate how the techniques of Chapter 9 combine in
a realistic investigation. They are worked at the level of "which technique, in which
order, and why" rather than as fully reduced datasets, and are intended as a starting
template for planning an actual measurement campaign on this instrument.
""")

h2("24.1 Corrosion screening of a metal coupon")
body("""
A typical low-cost corrosion screening study begins with open-circuit potential
monitoring (a CA run at a nominal, non-perturbing potential close to the freely-corroding
potential, used here simply to log the natural drift), followed by a small-amplitude EIS
sweep (Section 9.7) at the open-circuit potential to characterise the intact passive film
via its Rct and Cdl (Chapter 1.4) without perturbing or damaging it, and finally an LSV
scan (Section 9.2) from the open-circuit potential toward more positive potentials to
locate the pitting or breakdown potential, if the coating or passive film fails within the
instrument's compliance window (Section 5.2). Comparing Rct extracted from EIS before and
after an exposure period (for example, days of immersion in a test electrolyte) gives a
simple, standard indication of coating degradation over time, consistent with the general
approach of ASTM G3 (Section 23.1) even though this build does not claim compliance with
it.
""")

h2("24.2 Battery electrode half-cell characterisation")
body("""
A half-cell (single working electrode of the battery material under test, against a
reference and an oversized counter electrode, in an appropriate electrolyte) is typically
characterised with CV (Section 9.1) at a slow scan rate to locate the material's redox
couples, followed by galvanostatic cycling — repeated CP runs (Section 9.5) alternating
between a charge and discharge current setpoint — to obtain capacity and cycling
stability, and periodic EIS (Section 9.7) at a fixed state of charge to track how internal
resistance evolves with cycle number. This is the same general workflow used with
commercial battery test equipment (Chapter 20), scaled to this instrument's single-channel,
manual-mode-switching (Chapter 6.3) capability.
""")

h2("24.3 Enzyme biosensor development")
body("""
Amperometric biosensor development commonly starts with CV (Section 9.1) to establish the
mediator or enzyme cofactor's formal potential and confirm electrochemical activity at the
modified electrode, then moves to chronoamperometry (Section 9.4) at a fixed potential
selected from the CV data to build a calibration curve of steady-state current against
analyte concentration — the basis of most amperometric biosensor calibration. DPV (Section
9.3) is sometimes substituted for CV at this characterisation stage specifically for its
improved sensitivity (Section 9.3) when working with low-concentration analytes, before
settling on the fixed potential used for the final CA-based calibration curve.
""")

pagebreak()

# ==================================================================
# CHAPTER 25 — ENVIRONMENTAL & FIELD-USE CONSIDERATIONS
# ==================================================================
h1("Chapter 25 — Environmental and Field-Use Considerations")

h2("25.1 Temperature range")
body("""
The LM324's rated operating range and the ESP32 module's rated range both comfortably
exceed ordinary indoor laboratory conditions, but Section 1.8's caution about
temperature-dependent electrochemistry applies more strongly in field use, where ambient
temperature may vary considerably between measurements. Where practical, shelter the
instrument itself from direct sunlight and large temperature swings even if the
electrochemical cell itself must be exposed, since Section 4.5's noise/error budget and
Section 4.7's tolerance sensitivity both assume the analog front end is near the
temperature at which it was last calibrated (Chapter 10).
""")

h2("25.2 Humidity and condensation")
body("""
As with any exposed-PCB electronics, condensation on the board — from moving a cold
instrument into a humid environment, or from splashed electrolyte — risks both leakage
currents at the sensitive WE node (Chapter 11.3) and outright corrosion of exposed
copper. A conformally coated board, or at minimum an enclosure (Chapter 12) that keeps
the PCB itself sealed from the immediate cell environment while routing only the WE/RE/CE
leads outside, is recommended for any use case involving open containers of electrolyte
near the instrument.
""")

h2("25.3 Electromagnetic environment")
body("""
Field and industrial environments often carry far more electromagnetic interference than
a quiet laboratory bench — variable-frequency drives, switching power supplies, and radio
transmitters all radiate energy that can couple into the unshielded portions of the WE/RE
signal chain (Chapter 11.4) far more readily than the picoamp-to-microamp signals of
interest. Where this instrument must be used near such sources, prioritise shielded cell
leads, keep lead lengths as short as the application allows, and consider running a
dummy-cell baseline check (Section 13.2) in the actual deployment environment, not just
on the bench, before trusting field data quantitatively.
""")

pagebreak()

# ==================================================================
# CHAPTER 26 — MULTI-CHANNEL AND ARRAY EXTENSIONS
# ==================================================================
h1("Chapter 26 — Multi-Channel and Array Extensions")

body("""
This design implements a single three-electrode channel, matching its three-active-part
constraint (Chapter 2.1). Some applications — electrode-array biosensing, multi-cell
battery testing, or parallel corrosion-coupon screening — benefit from more than one
channel. This chapter outlines, at a concept level, how the existing architecture extends,
without implementing the extension in the firmware of Appendix A.
""")

h2("26.1 Time-multiplexed multi-cell measurement")
body("""
The simplest extension requires no additional analog hardware at all: since the analog
front end (Chapter 4) is addressed only through ESP32 GPIO/DAC/ADC pins, an external
analog multiplexer (for example, a CD4051-family 8-channel mux) placed between the WE/RE/CE
connectors and the LM324's inputs/output would let firmware select which of several
physical cells is connected to the single analog front end at any moment, measuring cells
one at a time in sequence — adequate for applications (like periodic corrosion-coupon
screening, Section 24.1) where cells do not need to be measured simultaneously.
""")

h2("26.2 True parallel multi-channel measurement")
body("""
Simultaneous measurement of multiple cells requires duplicating the analog front end
itself — an additional LM324 (or equivalent quad op-amp) per channel, each with its own
level-shift networks (Chapter 5) — while a single ESP32 can still service several channels
by using its second DAC output (GPIO26, unused in the single-channel design of Chapter 7)
and additional ADC1 channels for a second channel, with further channels requiring an
external multi-channel DAC/ADC (the same ADS1115/MCP4725 upgrade path noted in Section
17.2, scaled to more channels) since the ESP32 exposes only two native DAC channels and a
limited number of ADC1 pins.
""")

h2("26.3 Firmware implications")
body("""
Because the firmware's technique functions (Chapter 8.3) already take their setpoint and
read-back operations through the four abstracted helper functions (setEwe(), setIset(),
readCellCurrent_A(), readCellVoltage_V() — Chapter 8.2), extending to multiple channels is
architecturally a matter of parameterising those four functions by channel number and
either running one technique function per channel in sequence (time-multiplexed case,
Section 26.1) or maintaining separate state for each channel if true parallel operation
(Section 26.2) is implemented — a larger firmware change than the single-technique
addition illustrated in Chapter 19.1, but one that follows the same layering rather than
requiring a redesign of the technique logic itself.
""")

pagebreak()

# ==================================================================
# CHAPTER 27 — MAINTENANCE AND LONG-TERM CARE
# ==================================================================
h1("Chapter 27 — Maintenance and Long-Term Care")

h2("27.1 Routine maintenance")
body("""
Beyond the periodic re-calibration triggers listed in Chapter 10.1, routine care of this
instrument is minimal: keep the enclosure (Chapter 12) closed except when trimming RV1 or
servicing internals, inspect cell leads periodically for insulation damage or corrosion at
the electrode-connector end (a common failure point given repeated exposure to
electrolyte), and re-run the dummy-cell validation suite (Chapter 13.2–13.4) after any
mechanical shock, drop, or transport event, since a cracked solder joint on the sensitive
WE trace (Chapter 11.3) can silently degrade current-measurement accuracy without any
obvious external sign.
""")

h2("27.2 Firmware updates")
body("""
Because calibration constants are stored in NVS flash rather than in the sketch itself
(Chapter 8.5), routine firmware updates (bug fixes, new techniques per Chapter 19.1) do not
require re-calibration unless the update specifically touches setEwe(), setIset(), or the
read-back functions of Chapter 8.2. Recording each firmware change against the template in
Appendix L, and re-running the validation suite of Chapter 13 after any change that does
touch those functions, keeps a clear audit trail between firmware state and measurement
validity over the instrument's service life.
""")

h2("27.3 End-of-life and component replacement")
body("""
All three active components (Chapter 2.1) are through-hole- or module-mountable and
individually replaceable without discarding the whole board — fitting the LM324 in a
socket (Chapter 16) specifically to make this easy is recommended practice, since an
op-amp fault (from an ESD event or a miswired external connection) is one of the more
likely single-component failure modes given the exposed nature of the WE/RE/CE leads.
After any active-component replacement, treat the board as newly assembled: repeat the
bring-up checklist of Section 11.5 in full before returning it to service.
""")

pagebreak()

# ==================================================================
# APPENDIX A — FULL FIRMWARE LISTING
# ==================================================================
h1("Appendix A — Full Firmware Source Listing")
body("""
The following is the complete, verbatim contents of firmware/portable_potentiostat.ino,
the single Arduino sketch implementing all eight techniques described in Chapter 9, the
calibration wizard of Chapter 10, and the serial command protocol of Chapter 8.6. It
requires no libraries beyond the ESP32 Arduino core's built-in Preferences library.
""")
with open(FIRMWARE_PATH, "r") as f:
    firmware_text = f.read()
code_block(firmware_text)

pagebreak()

# ==================================================================
# APPENDIX B — PIN & CONNECTOR REFERENCE
# ==================================================================
h1("Appendix B — Pin and Connector Reference")

h2("B.1 ESP32")
table(
    ["Pin", "Firmware name", "Function"],
    [
        ["GPIO25", "DAC_PIN", "8-bit DAC -> R1 -> SET node"],
        ["GPIO34", "ADC_I_PIN", "Current read-back (from U1D)"],
        ["GPIO35", "ADC_V_PIN", "Cell/RE voltage read-back"],
        ["GPIO14", "MODE_SENSE_PIN", "S1 position sense (INPUT_PULLDOWN)"],
        ["GPIO27", "NEGRAIL_EN_PIN", "CJMCU-2662 shutdown/enable"],
        ["5V/VIN, GND", "-", "Power in, common ground"],
    ],
    widths=[1.5, 2.0, 3.0],
)

h2("B.2 LM324N (14-pin)")
table(
    ["Pin", "Signal", "Connects to"],
    [
        ["1", "U1A OUT", "Counter Electrode (CE)"],
        ["2", "U1A IN-", "S1 common"],
        ["3", "U1A IN+", "SET node"],
        ["4", "V+", "+5V rail"],
        ["5", "U1B IN+", "Reference Electrode (RE)"],
        ["6", "U1B IN-", "U1B OUT (unity feedback)"],
        ["7", "U1B OUT", "RE_buf: to S1, R5, feedback"],
        ["8", "U1C OUT", "Vtia: to R3, to S1 GALV path"],
        ["9", "U1C IN-", "Working Electrode (WE), Rf feedback"],
        ["10", "U1C IN+", "True GND"],
        ["11", "V-", "-5V rail"],
        ["12", "U1D IN+", "R3/R4 level-shift node"],
        ["13", "U1D IN-", "U1D OUT (unity feedback)"],
        ["14", "U1D OUT", "ESP32 GPIO34 (ADC_I_PIN)"],
    ],
    widths=[0.6, 1.6, 3.8],
)

h2("B.3 CJMCU-2662 (LM2662)")
table(
    ["Pin", "Connects to"],
    [
        ["VIN", "+5V rail"],
        ["GND", "Common ground"],
        ["VOUT", "-5V rail -> LM324 pin 11"],
        ["SHDN (if present)", "ESP32 GPIO27, or tie to VIN"],
    ],
    widths=[2.0, 4.0],
)

pagebreak()

# ==================================================================
# APPENDIX C — SERIAL COMMAND QUICK REFERENCE
# ==================================================================
h1("Appendix C — Serial Command Quick Reference")
body("115200 baud, 8N1. All commands are case-insensitive; parameters are comma-separated with no spaces.")
table(
    ["Command", "Syntax", "Units"],
    [
        ["Help", "HELP  or  ?", "-"],
        ["Calibrate", "CAL", "interactive"],
        ["Cyclic voltammetry", "CV,Estart,Ev1,Ev2,Eend,scanRate,stepE,cycles", "V,V,V,V,V/s,V,count"],
        ["Linear sweep voltammetry", "LSV,Estart,Eend,scanRate,stepE", "V,V,V/s,V"],
        ["Differential pulse voltammetry", "DPV,Estart,Eend,stepE,pulseAmp,pulseWidth_ms,period_ms", "V,V,V,V,ms,ms"],
        ["Chronoamperometry", "CA,Estep,duration_s,sampleInterval_ms", "V,s,ms"],
        ["Chronopotentiometry", "CP,Iset_A,duration_s,sampleInterval_ms", "A,s,ms"],
        ["Chronocoulometry", "CC,Estep,duration_s,sampleInterval_ms", "V,s,ms"],
        ["Impedance spectroscopy", "EIS,fStart_Hz,fEnd_Hz,numPoints,Edc,Eac", "Hz,Hz,count,V,V"],
        ["Mott-Schottky", "MSK,Estart,Eend,stepE,freq_Hz,Eac", "V,V,V,Hz,V"],
        ["Abort a running technique", "x", "(send at any time during a run)"],
    ],
    widths=[2.0, 3.4, 1.8],
)

pagebreak()

# ==================================================================
# APPENDIX D — CALIBRATION WORKSHEET
# ==================================================================
h1("Appendix D — Calibration Worksheet")
body("Photocopy or print this page and complete it once per physical board, per Chapter 10.")
table(
    ["Field", "Value", "Date"],
    [
        ["Board serial / identifier", "________________________", "____________"],
        ["Rf installed (ohms)", "________________________", "____________"],
        ["SET node @ DAC=0 (V)", "________________________", "____________"],
        ["SET node @ DAC=255 (V)", "________________________", "____________"],
        ["dacSlope (computed)", "________________________", "____________"],
        ["dacOffset (computed)", "________________________", "____________"],
        ["iZeroCounts", "________________________", "____________"],
        ["iAmpsPerCount", "________________________", "____________"],
        ["vZeroCounts", "________________________", "____________"],
        ["vVoltsPerCount", "________________________", "____________"],
        ["Dummy-cell CV check (13.2) pass/fail", "________________________", "____________"],
        ["Step-response check (13.4) pass/fail", "________________________", "____________"],
        ["Notes", "________________________", "____________"],
    ],
    widths=[2.4, 2.6, 1.2],
)

pagebreak()

# ==================================================================
# APPENDIX E — GLOSSARY
# ==================================================================
h1("Appendix E — Glossary")
glossary = [
    ("ADC", "Analog-to-Digital Converter; the ESP32's built-in 12-bit SAR ADC digitises the current and voltage read-back signals."),
    ("Ag/AgCl", "Silver/silver-chloride reference electrode, a common stable reference half-cell."),
    ("Anson equation", "Predicts a chronocoulometric charge response growing as the square root of time for a diffusion-controlled reaction."),
    ("Butler-Volmer equation", "Describes Faradaic current as a function of overpotential for an electrode reaction under mixed kinetic control."),
    ("CA", "Chronoamperometry: potential step, current vs. time."),
    ("CC", "Chronocoulometry: potential step, integrated charge vs. time."),
    ("CE", "Counter Electrode; carries the cell current sourced/sunk by the control amplifier."),
    ("Compliance window", "The range of potential (or, in galvanostatic mode, current-equivalent) the SET node can command given the level-shift network's gain and supply rails."),
    ("Cottrell equation", "Predicts a chronoamperometric current decaying as t^(-1/2) for a diffusion-controlled reaction."),
    ("CP", "Chronopotentiometry: constant current, potential vs. time (galvanostatic)."),
    ("CV", "Cyclic Voltammetry: triangular potential sweep, current vs. potential."),
    ("Cdl", "Double-layer capacitance, the capacitive element of the electrode/electrolyte interface."),
    ("DAC", "Digital-to-Analog Converter; the ESP32's built-in 8-bit DAC generates the SET-node excitation."),
    ("Diffusion coefficient (D)", "Rate constant describing how quickly a species moves through solution by diffusion."),
    ("DPV", "Differential Pulse Voltammetry: staircase with superimposed pulses, background-subtracted current vs. potential."),
    ("E deg prime (formal potential)", "The effective standard potential of a redox couple under the specific solution conditions of a measurement."),
    ("EIS", "Electrochemical Impedance Spectroscopy: frequency-domain measurement of complex impedance."),
    ("Faradaic current", "Current resulting from electron transfer in a redox reaction, as opposed to non-Faradaic (charging) current."),
    ("Flat-band potential (Efb)", "The potential at which no band bending exists at a semiconductor/electrolyte junction; extracted from Mott-Schottky analysis."),
    ("Galvanostatic", "Control mode in which current is the controlled (programmed) variable and potential is measured."),
    ("I2C", "Two-wire serial bus used by optional upgrade peripherals (MCP4725, ADS1115) discussed in Chapter 17."),
    ("Level-shift network", "The passive resistor summing junction that converts between the ESP32's unipolar 0-3.3V signals and the bipolar analog front end."),
    ("Lock-in amplifier", "A synchronous-demodulation technique that extracts a signal's amplitude and phase at a known reference frequency, used here in software for EIS."),
    ("LSB", "Least Significant Bit; the smallest resolvable increment of a digital converter."),
    ("LSV", "Linear Sweep Voltammetry: single-direction potential ramp, current vs. potential."),
    ("Mott-Schottky analysis", "Impedance-derived measurement of semiconductor space-charge capacitance vs. potential, used to extract flat-band potential and doping density."),
    ("Nd (donor density)", "Semiconductor doping density extracted from the slope of a Mott-Schottky plot."),
    ("Nernst equation", "Relates electrode potential to the concentration ratio of oxidised and reduced species at equilibrium."),
    ("NVS", "Non-Volatile Storage; the ESP32 flash partition used to persist calibration constants across power cycles."),
    ("Nyquist plot", "A plot of -Z'' vs. Z' used to visualise impedance spectra."),
    ("Overpotential (eta)", "The deviation of electrode potential from its equilibrium value."),
    ("POT/GALV", "Shorthand used throughout this document and firmware for potentiostatic and galvanostatic control modes."),
    ("Randles circuit", "Standard equivalent-circuit model of an electrode/electrolyte interface: Rs in series with Cdl parallel to (Rct + Zw)."),
    ("Rct", "Charge-transfer resistance, inversely proportional to exchange current density."),
    ("Reference electrode (RE)", "A high-stability, current-free electrode used to sense the electrolyte potential near the working electrode."),
    ("Rf", "Feedback resistor of the transimpedance amplifier (U1C); sets the current-measurement range."),
    ("Rs", "Uncompensated solution resistance between the reference electrode and working electrode."),
    ("SET node", "The level-shifted setpoint node feeding the control amplifier's non-inverting input (U1A pin 3)."),
    ("Tafel analysis", "Extraction of kinetic parameters from the linear region of a log(current) vs. overpotential plot at large overpotential."),
    ("TIA", "Transimpedance Amplifier; converts current to voltage, realised here by U1C."),
    ("Vtia", "The transimpedance amplifier's output voltage, equal to -I_cell x Rf."),
    ("Warburg impedance (Zw)", "Frequency-dependent impedance element representing semi-infinite linear diffusion, dominant at low EIS frequency."),
    ("WE", "Working Electrode; the electrode at which the reaction of interest occurs and whose potential is held at true ground by U1C."),
    ("Z prime, Z double-prime (Z', Z'')", "Real and imaginary parts of complex impedance, as reported by this instrument's EIS and Mott-Schottky implementations."),
    ("Anson equation", "Predicts chronocoulometric charge growth as the square root of time; see Appendix K.3."),
    ("Bode plot", "Impedance magnitude and phase plotted against log frequency, an alternative to the Nyquist plot for visualising EIS data."),
    ("C-rate", "Battery charge/discharge current normalised to the cell's rated capacity, used in chronopotentiometric battery testing (Section 23.2)."),
    ("Calibration wizard", "The firmware's interactive CAL routine (Chapter 10) that measures and stores the level-shift network's realised slope/offset."),
    ("Charge-transfer resistance", "See Rct."),
    ("Compliance", "The range of potential or current an instrument's control loop can actually sustain, bounded by supply rails and level-shift network gain."),
    ("Dummy cell", "A resistor or resistor-capacitor network standing in for a real electrochemical cell, used to validate instrument electronics independent of any chemistry (Section 13.2)."),
    ("Exchange current density (i0)", "The equal, opposing forward/reverse current density at equilibrium in the Butler-Volmer equation; a measure of intrinsic reaction kinetics."),
    ("Fick's second law", "Partial differential equation governing the time evolution of a diffusing species' concentration profile; source of the Cottrell equation (Appendix K.2)."),
    ("Half-cell", "A single electrode (often the working electrode of interest) characterised against a reference and counter electrode, common in battery-material research (Section 24.2)."),
    ("IR drop", "Ohmic potential drop through solution resistance; the problem three-electrode sensing (Section 1.1) is designed to avoid measuring as if it were Faradaic."),
    ("Loop compensation", "A small feedback capacitor added across a control or transimpedance amplifier to prevent oscillation with a reactive load (Sections 4.1, 4.3, 13.4)."),
    ("Open-circuit potential (OCP)", "The electrode potential at zero net current, i.e. the freely-corroding or equilibrium potential, often used as the starting point for further techniques (Section 24.1)."),
    ("Overpotential", "See eta."),
    ("Passive film", "A thin, often protective oxide layer that forms on some metals; its impedance and breakdown behaviour are common EIS/LSV investigative targets (Section 24.1)."),
    ("Sand equation", "Relates the transition time in chronopotentiometry to the applied current and bulk concentration, the galvanostatic analogue of the Cottrell equation (Section 9.5)."),
    ("Space-charge layer", "The charge-depleted or charge-accumulated region just inside a semiconductor at a semiconductor/electrolyte junction, whose capacitance is probed by Mott-Schottky analysis (Section 9.8)."),
    ("Trapezoidal integration", "The numerical integration method (Q += 0.5*(I+I_prev)*dt) used by runCC() to convert sampled current into charge (Section 9.6)."),
    ("Voltammogram", "The current-vs-potential curve produced by CV, LSV or DPV."),
]
table(["Term", "Definition"], glossary, widths=[1.6, 4.6])

pagebreak()

# ==================================================================
# APPENDIX F — REFERENCES
# ==================================================================
h1("Appendix F — References and Further Reading")
bullets([
    "A. J. Bard and L. R. Faulkner, Electrochemical Methods: Fundamentals and Applications, 2nd ed., Wiley, 2001 — standard graduate reference for the electrochemical theory in Chapter 1 and the technique descriptions in Chapter 9.",
    "J. Wang, Analytical Electrochemistry, 3rd ed., Wiley-VCH, 2006 — practical treatment of voltammetric and pulse techniques (Sections 9.1-9.3, 9.6).",
    "E. Barsoukov and J. R. Macdonald (eds.), Impedance Spectroscopy: Theory, Experiment, and Applications, 2nd ed., Wiley, 2005 — Randles circuit and Nyquist/Bode analysis (Chapter 1.4, Section 9.7).",
    "W. H. Mulder, J. H. Sluyters, T. Pajkossy and L. Nyikos, 'Tafel current at fractal electrodes: connection with admittance spectra', J. Electroanal. Chem., 285 (1990) — background for Warburg/diffusion impedance behaviour referenced in Section 1.4.",
    "K. Gelderman, L. Lee and S. W. Donne, 'Flat-Band Potential of a Semiconductor: Using the Mott-Schottky Equation', J. Chem. Educ., 84 (2007) 685 — accessible derivation of the Mott-Schottky relationship used in Section 9.8.",
    "Texas Instruments, LM2662 Switched Capacitor Voltage Converter datasheet — application circuit and switching-converter theory referenced in Chapter 3.",
    "Texas Instruments, LM324/LM324A/LM2902 Low-Power Quad Operational Amplifiers datasheet — input bias current, output swing, and bandwidth figures used throughout Chapter 4.",
    "Espressif Systems, ESP32 Technical Reference Manual and ESP32 Datasheet — DAC/ADC characteristics referenced in Chapter 7.",
    "Espressif Systems, esp-idf / Arduino-ESP32 core documentation for the Preferences (NVS) API used in Chapter 8.5.",
])

pagebreak()

# ==================================================================
# APPENDIX G — HOST-SIDE DATA LOGGING SCRIPT
# ==================================================================
h1("Appendix G — Example Host-Side Data Logging Script (Python)")
body("""
Because every technique streams plain CSV text terminated by a '#END' line (Chapter 8.3),
a very small host-side script is sufficient to capture a run to a file and, optionally,
plot it immediately. The script below is a complete, minimal example: it opens the serial
port, sends a command built from command-line arguments, and writes every subsequent line
to a timestamped CSV file until it sees '#END' or '#ABORTED'.
""")
code_block(
'''#!/usr/bin/env python3
"""Minimal serial logger for the portable potentiostat firmware.
Usage: python3 log_run.py /dev/ttyUSB0 "CV,-0.5,0.5,-0.5,0.5,0.05,0.005,2"
"""
import sys, time, serial, datetime

def main():
    port, command = sys.argv[1], sys.argv[2]
    ser = serial.Serial(port, 115200, timeout=2)
    time.sleep(2)                       # allow ESP32 auto-reset to settle
    ser.reset_input_buffer()
    ser.write((command + "\\n").encode("ascii"))

    stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    tech = command.split(",")[0]
    fname = f"{tech}_{stamp}.csv"

    with open(fname, "w") as f:
        while True:
            line = ser.readline().decode("ascii", errors="replace").strip()
            if not line:
                continue
            print(line)
            f.write(line + "\\n")
            if line.startswith("#END") or line.startswith("#ABORTED"):
                break
    print(f"Saved: {fname}")

if __name__ == "__main__":
    main()'''
)
body("""
This script deliberately does no parsing beyond locating the terminator lines, so it works
unmodified for every technique in Chapter 9 — the CSV header line (e.g. '#CV t_s,E_V,I_A')
is preserved in the output file and is sufficient for a downstream plotting script (using,
for example, pandas.read_csv with comment='#' to skip header/footer marker lines, or a
simple manual split on the header row) to load and label axes correctly for any technique
without technique-specific logic on the host side.
""")

pagebreak()

# ==================================================================
# APPENDIX H — INDEX OF FIGURES AND TABLES
# ==================================================================
h1("Appendix H — Index of Figures and Tables")
h2("Figures")
bullets([
    "Figure 1.1 — Randles equivalent circuit",
    "Figure 1.2 — Idealised Nyquist plot",
    "Figure 2.1 — System block diagram",
    "Figure 4.1 — Complete analog front-end schematic",
    "Figure 9.1 — CV excitation waveform and resulting voltammogram",
    "Figure 9.2 — DPV excitation waveform",
    "Figure 9.3 — DPV response peak",
    "Figure 9.4 — CA/CC response curves",
])
h2("Tables")
bullets([
    "Table 2.1 — Technique-to-loop-mode mapping",
    "Table 3.1 — Power budget",
    "Table 4.1 — Stage-by-stage summary of the four LM324 sections",
    "Table 7.1 — ESP32 GPIO map",
    "Table 9.1 — Technique quick reference",
    "Table 10.1 — Calibration constants reference",
    "Table 14.1 — Troubleshooting guide",
    "Table 16.1 — Bill of materials and cost estimate",
    "Table 17.1 — Upgrade path",
    "Table 18.1 — Mott-Schottky worked example data",
    "Table 20.1 — Comparison with commercial potentiostats",
    "Table B.1-B.3 — Pin and connector reference (ESP32, LM324N, CJMCU-2662)",
    "Table C.1 — Serial command quick reference",
    "Table D.1 — Calibration worksheet",
    "Table E.1 — Glossary",
    "Table I.1 — Suggested supplier part numbers",
])

pagebreak()

# ==================================================================
# APPENDIX I — SUGGESTED SUPPLIER PART NUMBERS
# ==================================================================
h1("Appendix I — Suggested Supplier Part Numbers")
body("""
Table I.1 lists representative, non-exclusive part numbers to make sourcing easier;
equivalent parts from other manufacturers work equally well provided they meet the same
basic specification noted in Chapter 16's bill of materials.
""")
table(
    ["Ref", "Example part number", "Manufacturer", "Package"],
    [
        ["U1", "LM324N", "Texas Instruments / STMicroelectronics / onsemi", "PDIP-14"],
        ["—", "CJMCU-2662", "generic breakout (LM2662 die)", "Breakout module"],
        ["—", "ESP32-DevKitC / ESP32-WROOM-32 dev board", "Espressif (or compatible clones)", "Module on carrier board"],
        ["R1–R6, Rf", "RC0805FR-0710KL (10 kΩ, 1%)", "Yageo", "0805 SMD or THT equivalent"],
        ["RV1", "3296W-1-103LF", "Bourns", "Multi-turn trimpot, THT"],
        ["S1", "MTS-202-A1", "generic", "PCB/panel-mount DPDT toggle"],
        ["C1, decoupling caps", "CL21B104KBCNNNC (100 nF X7R)", "Samsung Electro-Mechanics", "0805 SMD or THT equivalent"],
        ["Bulk cap", "10 µF X5R/tantalum, 16V or higher", "generic", "0805/1206 SMD or THT"],
    ],
    widths=[1.1, 2.3, 2.2, 1.4],
)

pagebreak()

# ==================================================================
# APPENDIX J — EXAMPLE PLOTTING SCRIPT
# ==================================================================
h1("Appendix J — Example Plotting Script (Python / matplotlib)")
body("""
The script below loads a CSV file produced by Appendix G's logger and produces the
conventional plot for whichever technique the file's header line identifies —
current vs. potential for CV/LSV/DPV, current or charge vs. time for CA/CC, potential vs.
time for CP, and a Nyquist plot for EIS/Mott–Schottky. It is intended as a starting point
for a lab's own analysis pipeline, not as a polished, general-purpose tool.
""")
code_block(
'''#!/usr/bin/env python3
"""Plot a CSV file produced by log_run.py (Appendix G)."""
import sys, csv
import matplotlib.pyplot as plt

def load(fname):
    header, rows = None, []
    with open(fname) as f:
        for line in f:
            line = line.strip()
            if line.startswith("#") and header is None and "," in line:
                header = line.lstrip("#").split(",")
            elif line.startswith("#"):
                continue
            elif line:
                rows.append([float(x) for x in line.split(",")])
    return header, rows

def main():
    fname = sys.argv[1]
    header, rows = load(fname)
    cols = list(zip(*rows))
    data = dict(zip(header, cols))

    fig, ax = plt.subplots(figsize=(6, 4.5))
    if "E_V" in data and "I_A" in data:
        ax.plot(data["E_V"], data["I_A"], "-o", ms=2)
        ax.set_xlabel("E (V)"); ax.set_ylabel("I (A)")
    elif "t_s" in data and "I_A" in data:
        ax.plot(data["t_s"], data["I_A"], "-")
        ax.set_xlabel("t (s)"); ax.set_ylabel("I (A)")
    elif "t_s" in data and "E_V" in data:
        ax.plot(data["t_s"], data["E_V"], "-")
        ax.set_xlabel("t (s)"); ax.set_ylabel("E (V)")
    elif "Zreal_ohm" in data and "Zimag_ohm" in data:
        ax.plot(data["Zreal_ohm"], [-z for z in data["Zimag_ohm"]], "-o", ms=3)
        ax.set_xlabel("Z' (ohm)"); ax.set_ylabel("-Z'' (ohm)")
        ax.set_aspect("equal", adjustable="box")
    else:
        print("Unrecognized column set:", header); return

    ax.set_title(fname)
    fig.tight_layout()
    fig.savefig(fname.replace(".csv", ".png"), dpi=150)
    plt.show()

if __name__ == "__main__":
    main()'''
)

pagebreak()

# ==================================================================
# APPENDIX K — EXTENDED DERIVATIONS
# ==================================================================
h1("Appendix K — Extended Derivations")

h2("K.1 Linearising Butler–Volmer at small overpotential")
body("""
Starting from the full Butler–Volmer equation of Section 1.2:

i = i0 [ exp(αnFη/RT) − exp(−(1−α)nFη/RT) ]

for small η, expand each exponential to first order, exp(x) ≈ 1 + x:

i ≈ i0 [ (1 + αnFη/RT) − (1 − (1−α)nFη/RT) ] = i0 [ αnFη/RT + (1−α)nFη/RT ] = i0·nFη/RT

which is Ohmic in η with an effective resistance Rct = RT/(nFi0) — the charge-transfer
resistance quoted without derivation in Section 1.2 and used throughout the Randles
circuit discussion (Section 1.4) and the EIS worked example (Section 18.5).
""")

h2("K.2 The Cottrell equation from Fick's second law")
body("""
For semi-infinite linear diffusion to a planar electrode following a potential step to
the diffusion-limited plateau, the boundary conditions are C(x,0) = C∞ for x>0, C(0,t) = 0
for t>0 (surface concentration driven to zero at the diffusion-limited potential), and
C(∞,t) = C∞. Solving Fick's second law, ∂C/∂t = D·∂²C/∂x², under these conditions gives
the surface concentration gradient:

(∂C/∂x)|x=0 = C∞ / √(πDt)

and since the diffusion-limited current is i = nFAD·(∂C/∂x)|x=0, substituting gives the
Cottrell equation quoted in Section 1.3 and used in the worked example of Section 18.3:

i(t) = nFAC∞ √(D/(πt))
""")

h2("K.3 The Anson equation by integration")
body("""
Integrating the Cottrell current of Appendix K.2 with respect to time from 0 to t gives
the chronocoulometric charge:

Q(t) = ∫[0,t] nFAC∞√(D/(πτ)) dτ = nFAC∞√(D/π) · ∫[0,t] τ^(-1/2) dτ
     = nFAC∞√(D/π) · 2√t = 2nFAC∞√(Dt/π)

matching the Anson equation used in Section 9.6 and the worked example of Section 18.4,
and confirming the factor-of-two relationship between the Cottrell current at time t and
the Anson charge at the same time noted there.
""")

h2("K.4 Randles–Ševčík peak current")
body("""
A full derivation of the Randles–Ševčík equation requires solving the coupled
diffusion/kinetics boundary-value problem under a linearly time-varying potential and is
beyond the scope of this appendix (see Bard and Faulkner, Appendix F, cited in Appendix F
of this document); the result, used without derivation in Section 9.1 and Section 18.1, is:

ip = (2.69×10^5)·n^(3/2)·A·D^(1/2)·C·v^(1/2)   (SI-mixed units as conventionally tabulated)

with the characteristic v^(1/2) scan-rate dependence that Section 9.1 identifies as the
diagnostic signature of a diffusion-controlled (as opposed to adsorption-controlled)
process.
""")

pagebreak()

# ==================================================================
# APPENDIX L — FIRMWARE CHANGE LOG TEMPLATE
# ==================================================================
h1("Appendix L — Firmware Change Log Template")
body("""
Any firmware modification following the customisation guidance of Chapter 19 should be
logged against the board it was applied to, alongside the calibration worksheet of
Appendix D, since a firmware change that touches setEwe(), setIset(), or either read-back
function (Chapter 8.2) generally requires re-calibration (Chapter 10.1).
""")
table(
    ["Date", "Firmware change", "Sections/functions touched", "Re-cal required?"],
    [
        ["____________", "________________________________", "________________________", "Y / N"],
        ["____________", "________________________________", "________________________", "Y / N"],
        ["____________", "________________________________", "________________________", "Y / N"],
        ["____________", "________________________________", "________________________", "Y / N"],
        ["____________", "________________________________", "________________________", "Y / N"],
    ],
    widths=[1.1, 2.4, 2.0, 1.0],
)

pagebreak()

# ==================================================================
# APPENDIX M — WORKED CALIBRATION EXAMPLE
# ==================================================================
h1("Appendix M — Worked Calibration Example")
body("""
Table M.1 shows a completed example of the worksheet in Appendix D, from a hypothetical
board with Rf = 10.0 kΩ, to illustrate realistic magnitudes for each constant. Use it as a
sanity check that your own board's CAL output (Chapter 10.3) is in a comparable range, not
as a substitute for actually calibrating your specific board.
""")
table(
    ["Field", "Example value"],
    [
        ["Rf installed", "10,000 Ω"],
        ["SET node @ DAC=0", "-0.812 V"],
        ["SET node @ DAC=255", "0.798 V"],
        ["dacSlope", "0.00631 V/code"],
        ["dacOffset", "-0.812 V"],
        ["iZeroCounts", "2051"],
        ["iAmpsPerCount", "1.611e-8 A/count"],
        ["vZeroCounts", "2049"],
        ["vVoltsPerCount", "1.611e-3 V/count"],
    ],
    widths=[2.6, 2.4],
)
body("""
Applying these example constants, an ADC_I reading of 2400 counts would convert to a
current of (2400 − 2051) × 1.611×10⁻⁸ ≈ 5.62 µA, illustrating the calculation performed by
readCellCurrent_A() (Chapter 8.2) for every current sample in every technique in Chapter 9.
""")

doc.save(OUT_PATH)
print("Final saved:", OUT_PATH)
