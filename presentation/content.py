# -*- coding: utf-8 -*-
"""Slide-by-slide content specification for the BMS course presentation.
Shared by the PPTX builder and the QA preview renderer.

Item types inside `blocks`:
  ("bullets", [ (level, [run, run, ...]), ... ])      bulleted list; run = (text, style-dict)
  ("para",    [run, ...])                              plain paragraph (no bullet)
  ("gap",     points)                                  vertical spacer
  ("note",    [run, ...])                              small muted caption line
"""


# ---------------------------------------------------------------- palette (from Presentation_Template.pptx)
ORANGE  = "FF4904"   # brand accent (lines, headlines, logo)
ORANGE2 = "F36023"   # secondary orange (title slide)
NAVY    = "071230"   # headline/body dark
NAVY2   = "121831"   # title-slide dark band
GRAYTAG = "E9E9E9"   # top-right tag fill
GRAYMU  = "D9D9D9"   # footer text
GRAYL   = "C1C4CA"   # light gray (divider secondary text)
MUTE    = "8A8F98"   # captions
CARDGR  = "F2F3F5"   # card fill (slightly darker than white)

# geometry (inches), 13.333 x 7.5 slide
CX0, CX1 = 0.92, 12.41          # content x range
CT0, CT1 = 2.00, 6.78           # content y range
CW = CX1 - CX0                  # 11.49
COL_GAP = 0.42
COLW = (CW - COL_GAP) / 2       # 5.535
COL1X = CX0
COL2X = CX0 + COLW + COL_GAP    # 6.875

def R(text, **st):
    """run spec shortcut"""
    return (text, st)

# =====================================================================
#  TITLE SLIDE (edits to template slide 1)
# =====================================================================
TITLE = {
    "purpose": "Knowledge Sharing Session \u2014 Dr. Ania's BMS Course",
    "date": "August 31, 2026",
    "project": "Cell Behaviors & BMS Reliability",
    "project_size": 2600,
}

# =====================================================================
#  SLIDES
# =====================================================================
# layout types: content | divider | closing
# content fields: tag, headline, blocks | (left/right blocks) | table | image | cards
SLIDES = [
# ---------------------------------------------------------------- agenda
dict(
    kind="content", tag="Agenda", headline="Two topics from Ania's BMS Course",
    cards=[
        dict(badge="PART 1", title="Cell behaviors and models", items=[
            "Terminology: capacity & State of Charge",
            "OCV \u2014 the ground truth for SOC estimation",
            "Impedance & the I\u00b7R drop",
            "Time-dependent response & equivalent circuits",
            "Aging and State of Health",
        ]),
        dict(badge="PART 2", title="Reliability & accelerated lifetime testing", items=[
            "Design lifetime & the weakest component",
            "Arrhenius equation & acceleration factor",
            "AEC-Q100 worked example \u2014 and its caveats",
            "Mission profiles for real BMS applications",
            "Test flow & design-for-reliability",
        ]),
    ],
    bottom_note=[R("Source: Ania's BMS Course by Ania Mitros, PhD \u2014 ofb.net/~ania/teaching/BMS-course \u2014 lecture videos are linked on the References slide.", size=11, color=MUTE, italic=True)],
),
# ---------------------------------------------------------------- divider 1
dict(
    kind="divider", part="PART 1", title="Cell behaviors and models",
    subtitle="How a Li-ion cell actually behaves \u2014 and the simplest models that capture it well enough to architect a BMS.",
    foot="Course video: \u201cBattery Cell Behaviors and Models\u201d \u2014 youtu.be/4e63NhYc5Mo",
),
# ---------------------------------------------------------------- S3 why
dict(
    kind="content", tag="Cell behaviors & models", headline="Why BMS design starts with cell behavior",
    left=[("bullets", [
        (0, [R("A BMS must "), R("estimate SOC", bold=True), R(", limit power, balance cells, and flag failures \u2014 all built on "), R("models of cell behavior", bold=True)]),
        (0, [R("Goal: just enough understanding of cell behaviors to "), R("optimize battery management architecture", bold=True)]),
        (0, [R("Cell construction: "), R("anode"), R(" and "), R("cathode"), R(", with lithium ions flowing through the "), R("electrolyte", bold=True)]),
        (0, [R("Formats: "), R("cylindrical, prismatic, pouch"), R(" \u2014 the behaviors we cover are format-independent")]),
        (0, [R("Roadmap: terminology \u2192 OCV \u2192 impedance \u2192 time response \u2192 aging")]),
    ])],
    right=[("card", dict(
        title=None,
        body=[R("\u201cTo understand battery management, we need a basic understanding of some battery cell behaviors.\u201d", size=17, italic=True, color=NAVY)],
        who=[R("\u2014 Ania Mitros, PhD", size=12, color=ORANGE, bold=True)],
    ))],
    notes="Frame the session: the BMS is only as good as its understanding of the cell. Everything in this part is motivated by what the BMS needs to estimate or control.",
),
# ---------------------------------------------------------------- S4 terminology
dict(
    kind="content", tag="Cell behaviors & models", headline="Terminology: capacity and State of Charge",
    left=[("bullets", [
        (0, [R("Capacity (Ah)"), R(": amount of charge a cell can store \u2014 measured in amp-hours (Ah) or coulombs (C)")]),
        (0, [R("Nominal capacity"), R(": charge the cell can supply "), R("when new (not aged)", bold=True)]),
        (0, [R("Residual discharge capacity"), R(": charge still available to a load"), R(" (drives SOC)")]),
        (0, [R("Residual charge capacity"), R(": charge still accepted before full")]),
        (0, [R("State of Charge:"), R("  SOC = residual discharge capacity / total capacity", bold=True)]),
        (0, [R("SOC cannot be measured directly \u2014 it is always "), R("estimated", bold=True), R(". We need OCV (next slides).")]),
    ])],
    right=[("table", dict(title="Worked example from the course", widths=[2.9, 2.2],
        header=["Quantity", "Value"],
        rows=[
            ["Total capacity", "5.5 Ah"],
            ["Residual discharge cap.", "3.3 Ah"],
            ["Residual charge cap.", "2.2 Ah"],
            ["SOC", "3.3 / 5.5 = 60 %"],
        ]))],
    notes="Anchor terms early: SOC is a ratio of capacities, not a voltage. The 60% example is the course's worked example.",
),
# ---------------------------------------------------------------- S5 OCV
dict(
    kind="content", tag="Cell behaviors & models", headline="OCV: Open Circuit Voltage",
    left=[("bullets", [
        (0, [R("OCV"), R(" = cell voltage when disconnected (open terminals, no current)")]),
        (0, [R("OCV is a function of SOC"), R(" \u2014 one voltage maps to one state of charge")]),
        (0, [R("\u21d2 OCV is "), R("key to SOC estimation", bold=True, color=ORANGE), R(" \u2014 the ground truth")]),
        (0, [R("OCV is also a function of "), R("temperature"), R(" \u2014 a second input for any estimator")]),
        (0, [R("OCV does "), R("not", bold=True), R(" include the I\u00d7R drop from current flow, nor time-dependent effects \u2014 next topics")]),
    ])],
    right=[("image", dict(path="fig_ocv_soc.png", caption="Schematic Li-ion OCV\u2013SOC curve (curves: Zhang 2018)."))],
    notes="OCV is the honest rest voltage of the cell. Because it depends monotonically on SOC, a rested cell's voltage tells you its SOC.",
),
# ---------------------------------------------------------------- S6 hysteresis
dict(
    kind="content", tag="Cell behaviors & models", headline="OCV: hysteresis \u2014 history matters",
    left=[("bullets", [
        (0, [R("Hysteresis"), R(" = difference between the OCV curves in "), R("charge"), R(" versus in "), R("discharge")]),
        (0, [R("Measured for NMC cells (Ovejas 2019); the size of the effect is "), R("chemistry-dependent", bold=True)]),
        (0, [R("Consequence: the rested voltage depends on "), R("recent history", bold=True), R(" \u2014 an SOC estimator must know which branch it is on")]),
        (0, [R("Key points recap:")]),
        (1, [R("OCV = f(SOC) \u2014 ground truth")]),
        (1, [R("OCV = f(temperature)")]),
        (1, [R("OCV subject to hysteresis \u2014 "), R("smallest effect of the three", bold=True)]),
    ])],
    right=[("image", dict(path="fig_hysteresis.png", caption="Charge vs. discharge OCV branches (schematic; plot for NMC: Ovejas 2019)."))],
    notes="Charge branch sits above discharge branch. Mention OCV temperature dependence is small but relevant for wide-temperature products.",
),
# ---------------------------------------------------------------- S7 IR drop
dict(
    kind="content", tag="Cell behaviors & models", headline="Cell impedance: the I\u00d7R drop",
    left=[("bullets", [
        (0, [R("With current flowing, the terminal voltage sags: "), R("V"), R("TERM", sub=True), R(" = OCV \u2212 I\u00b7R", bold=True), R("0", sub=True, bold=True)]),
        (0, [R("Worked example from the course:")]),
        (1, [R("OCV = 4.2 V,  load current I"), R("LOAD", sub=True), R(" = 9 A,  R"), R("0", sub=True), R(" = 15 m\u03a9")]),
        (1, [R("V"), R("TERM", sub=True), R(" = 4.2 \u2212 (9 A)\u00d7(15 m\u03a9) = "), R("4.065 V", bold=True, color=ORANGE)]),
        (0, [R("An instantaneous 0.135 V sag \u2014 visible the moment the load connects")]),
        (0, [R("R"), R("0", sub=True), R(" models "), R("electrolyte resistance and contact resistance", bold=True)]),
    ])],
    right=[("image", dict(path="fig_ir_drop.png", caption="R-int model: OCV source + series resistance R\u2080."))],
    notes="This example is straight from the course. Emphasize 'instantaneous' \u2014 R0 acts immediately, unlike the slow effects of the next slides.",
),
# ---------------------------------------------------------------- S8 impedance varies
dict(
    kind="content", tag="Cell behaviors & models", headline="Impedance is not a constant",
    left=[("bullets", [
        (0, [R("R"), R("0", sub=True), R(" and the transient response "), R("vary with SOC, temperature, current, and age", bold=True)]),
        (0, [R("The I\u00d7R drop grows as the cell approaches "), R("empty (low SOC)", bold=True), R(" \u2014 exactly where the voltage window is tightest")]),
        (0, [R("Even the simple R-int model reproduces the gross discharge curves well (course: measured vs. calculated)")]),
        (0, [R("Aged cells show "), R("higher impedance"), R(" \u2014 they lose usable capacity under load long before they lose it on paper "), R("(\u2018Aging\u2019 section)", color=MUTE)]),
    ])],
    right=[("card", dict(
        title="Why you should care",
        body=[R("The usable voltage window of a battery-powered product is fixed by design. Impedance eats that window from the inside \u2014 under load, at low SOC, and increasingly with age.", size=15, color=NAVY)],
        who=None,
    ))],
    notes="Bridge slide: impedance is simple (Ohm's law) but its value depends on everything. This motivates measuring under realistic conditions.",
),
# ---------------------------------------------------------------- S9 pulse response
dict(
    kind="content", tag="Cell behaviors & models", headline="Time-dependent response to a current pulse",
    left=[("bullets", [
        (0, [R("Apply a current pulse to a nearly full cell:")]),
        (1, [R("instant step"), R(" \u2014 the I\u00b7R"), R("0", sub=True), R(" drop"), R(" (Ohmic)", color=MUTE)]),
        (1, [R("slow relaxation"), R(" \u2014 continues drifting while loaded")]),
        (1, [R("on release: instant step back, then "), R("depolarization / voltage equilibration", bold=True), R(" toward OCV")]),
        (0, [R("Partly the cell discharging (SOC drops), partly "), R("internal dynamics we must model", bold=True)]),
        (0, [R("An R"), R("0", sub=True), R("-only model cannot reproduce this \u2014 we need time dependence")]),
        (0, [R("Data: Dr. Phillip Kollmeyer pulse-test dataset (Mendeley Data)", color=MUTE)]),
    ])],
    right=[("image", dict(path="fig_pulse_response.png", caption="Pulse test on a nearly-full cell: two time scales of response."))],
    notes="Two phenomena at two speeds: Ohmic (instant) and polarization (seconds-minutes). The relaxation is why you can't infer OCV immediately after a load.",
),
# ---------------------------------------------------------------- S10 RC model
dict(
    kind="content", tag="Cell behaviors & models", headline="Equivalent-circuit model: R\u2080 + R\u2081\u2016C\u2081",
    left=[("bullets", [
        (0, [R("Add "), R("one parallel RC pair", bold=True), R(" to capture the slow part \u2014 the Thevenin model")]),
        (0, [R("R"), R("0", sub=True), R(": electrolyte resistance"), R("      R"), R("1", sub=True), R(": charge-transfer resistance"), R("      C"), R("1", sub=True), R(": double-layer capacitance")]),
        (0, [R("R"), R("1", sub=True), R("\u2016C"), R("1", sub=True), R(" models charge build-up and reaction kinetics at the "), R("electrolyte\u2013electrode interface", bold=True)]),
        (0, [R("The RC time constant reproduces depolarization after a pulse")]),
        (0, [R("Fit R"), R("0", sub=True), R(", R"), R("1", sub=True), R(", C"), R("1", sub=True), R(" to measured pulse data")]),
        (0, [R("Refresher: derive it yourself, run an LTspice simulation, or follow the \u201cParallel RC circuit\u201d tutorial suggested in the course", color=MUTE)]),
    ])],
    right=[("image", dict(path="fig_rc_model.png", caption="R-int (left) vs. Thevenin 1-RC model (right)."))],
    notes="The Thevenin model is the workhorse of embedded BMS algorithms \u2014 cheap to simulate, captures both effects seen in the pulse test.",
),
# ---------------------------------------------------------------- S11 family of models
dict(
    kind="content", tag="Cell behaviors & models", headline="A family of models \u2014 pick your complexity",
    left=[("table", dict(title="Randles circuit elements (electrochemical motivation)", widths=[1.4, 3.15],
        header=["Element", "Physical meaning"],
        rows=[
            ["R\u209b", "electrolyte resistance"],
            ["Rct", "charge-transfer resistance at the interface"],
            ["Cdl", "double-layer capacitance at the interface"],
            ["Z\u1d65", "Warburg impedance \u2014 Li-ion diffusion in electrodes"],
        ])),
        ("gap", 10),
        ("note", [R("Warburg impedance has no simple differential-equation form \u21d2 hard to implement in code.", size=10.5, color=MUTE, italic=True)]),
    ],
    right=[("bullets", [
        (0, [R("Randles circuit: based on electrochemical principles (\u2026maybe)", color=MUTE)]),
        (0, [R("In practice: "), R("OCV + R\u2080 with 1\u20132 RC pairs often suffice", bold=True)]),
        (0, [R("Stack more RC pairs for a better fit over more time scales")]),
        (0, [R("Deeper dive: Prof. Gregory Plett, ECE5710 notes (UCCS) \u2014 the software/modeling counterpart to this course", color=MUTE)]),
    ])],
    notes="Don't over-model: each added element must be fitted and validated. 1-2 RC pairs is usually the sweet spot for BMS work.",
),
# ---------------------------------------------------------------- S12 aging & SOH
dict(
    kind="content", tag="Cell behaviors & models", headline="Aging and State of Health (SOH)",
    left=[("bullets", [
        (0, [R("Aging increases with: "), R("calendar time, high temperature, high currents, high SOC", bold=True)]),
        (0, [R("Mechanisms: "), R("SEI"), R(" (solid electrolyte interphase) "), R("grows with age", bold=True), R("; electrolyte & contact impedances increase; charge-transfer resistance increases")]),
        (0, [R("Effects: "), R("capacity decreases, impedance increases, susceptibility to failure rises", bold=True)]),
        (0, [R("SOH is "), R("ambiguous", bold=True, color=ORANGE), R(": it can refer to capacity fade and/or impedance increase")]),
        (0, [R("Common quantification (capacity only): "), R("SOH = Q"), R("measured", sub=True), R(" / Q"), R("nominal", sub=True, bold=True)]),
    ])],
    right=[("card", dict(
        title="Aged cell model",
        body=[R("Same equivalent circuit \u2014 but R\u2080 and R\u2081 grow, and the OCV curve shrinks with lost capacity. Aging touches every parameter of the model.", size=15, color=NAVY)],
        who=None,
    ))],
    notes="Define SOH operationally for your product: capacity-based, resistance-based, or both. People will quote SOH loosely \u2014 ask which one they mean.",
),
# ---------------------------------------------------------------- S13 aging data
dict(
    kind="content", tag="Cell behaviors & models", headline="Aging accelerates with SoC and temperature",
    left=[("bullets", [
        (0, [R("NCA cells stored at "), R("100% SoC (4.2 V)"), R(" degraded to "), R("~96%", bold=True), R(" of initial capacity; cells near "), R("0% SoC (~3 V) degraded least", bold=True)]),
        (0, [R("Same storage time, different temperature (all chemistries):")]),
        (1, [R("25 \u00b0C \u2192 ~96% \u00b7 40 \u00b0C \u2192 ~91% \u00b7 50 \u00b0C \u2192 ~87%", bold=True)]),
        (0, [R("At 25 \u00b0C all chemistries age similarly; "), R("NMC is most sensitive", bold=True), R(" to high SoC and to high temperature")]),
        (0, [R("Calendar aging proceeds even when the battery is not used \u2014 storage is a design input", color=MUTE)]),
    ])],
    right=[("image", dict(path="fig_aging.png", caption="Schematic after Keil 2016 (J. Electrochem. Soc. 2.0411609)."))],
    notes="Two takeaways customers can act on: don't store at 100% SoC, and keep packs cool. These are free lifetime wins.",
),
# ---------------------------------------------------------------- S14 leaf case study
dict(
    kind="content", tag="Cell behaviors & models", headline="Case study: 2011\u20132012 Nissan Leaf in Arizona",
    left=[("bullets", [
        (0, [R("Owners reported "), R("1 of 12 capacity bars (8.3%) lost in the first year", bold=True), R(" \u2014 in the hot Phoenix climate")]),
        (0, [R("Nissan initially claimed a "), R("dashboard instrumentation problem", bold=True)]),
        (0, [R("Leaf owners organized a "), R("controlled range test in Phoenix", bold=True), R(" \u2014 confirming the range loss")]),
        (0, [R("The Leaf pack is "), R("air-cooled", bold=True, color=ORANGE), R(" \u2014 unlike the liquid-cooled designs of other carmakers")]),
        (0, [R("Pause & think"), R(": what did Nissan's mechanical engineers do differently?", italic=True)]),
    ])],
    right=[("card", dict(
        title="Take-away",
        body=[R("High temperature + high daily SOC = the exact accelerators from the aging data. Thermal management and charge strategy are first-order lifetime design decisions, not luxuries.", size=15.5, color=NAVY)],
        who=None,
    ))],
    notes="Good discussion slide for colleagues: ask what they would have done differently before revealing the answer (active thermal management).",
),
# ---------------------------------------------------------------- S15 aging impedance
dict(
    kind="content", tag="Cell behaviors & models", headline="Aging: impedance steals usable energy",
    left=[("bullets", [
        (0, [R("Capacity fade is only half of aging \u2014 "), R("impedance rises too", bold=True)]),
        (0, [R("\u0394V = I"), R("LOAD", sub=True), R(" \u00d7 \u0394R"), R("0", sub=True), R(": the aged cell's larger I\u00d7R drop hits the "), R("minimum operating voltage earlier", bold=True)]),
        (0, [R("Result: capacity that exists on paper is "), R("unavailable at useful load currents", bold=True, color=ORANGE), R(", and power at low SOC falls")]),
        (0, [R("Measured on a 3.7 V 2600 mAh ICR cylindrical cell, cycled at 1C/1C (Xia 2021):")]),
        (1, [R("80% capacity after "), R("90 cycles", bold=True, color=ORANGE), R(" \u2014 datasheet promises "), R("300 cycles", bold=True), R(" (at 0.5C/1.0C, 25 \u00b0C)")]),
        (1, [R("Gentler conditions in the datasheet \u21d2 3\u00d7 longer claimed life \u2014 read the conditions!", color=MUTE)]),
    ])],
    right=[("card", dict(
        title="SOH ambiguity, quantified",
        body=[R("In the same experiment, capacity reached 80% while impedance had already grown substantially. Two honest SOH numbers \u2014 one for energy, one for power.", size=15, color=NAVY)],
        who=None,
    ))],
    notes="Connect back to the R-int model: same capacity, but the drop eats the margin to the minimum voltage. Datasheet vs. real conditions matters.",
),
# ---------------------------------------------------------------- divider 2
dict(
    kind="divider", part="PART 2", title="Reliability & accelerated lifetime testing",
    subtitle="Ship products that last their design lifetime \u2014 and prove it in weeks of testing instead of years of waiting.",
    foot="Course videos: \u201cReliability part 1\u201d \u2014 youtu.be/fYD-VTKtOMA   \u00b7   \u201cReliability part 2\u201d \u2014 youtu.be/vxBneEeP9S4",
),
# ---------------------------------------------------------------- S16 why reliability
dict(
    kind="content", tag="Reliability & lifetime testing", headline="Why engineer for reliability?",
    left=[("bullets", [
        (0, [R("Design lifetime"), R(" = target for the "), R("minimum time that all units work", bold=True), R(" \u2014 not a target for failure")]),
        (0, [R("Both directions hurt the business:")]),
        (1, [R("Over-design", bold=True), R(" \u2192 reduced profit margin on every unit")]),
        (1, [R("Under-design", bold=True), R(" \u2192 warranty costs and reputation")]),
        (0, [R("Lifetime expectations are application-specific and decades apart"), R(" \u2014 see the table", color=MUTE)]),
    ])],
    right=[("table", dict(title="Typical application lifetimes (course data)", widths=[2.5, 2.6],
        header=["Application", "Lifetime"],
        rows=[
            ["E-skateboard", "2\u20133 yr"],
            ["Phone", "2\u20138 yr"],
            ["Car", "8 yr"],
            ["Home appliances", "9\u201315 yr"],
            ["Tesla Powerwall", "10 yr"],
            ["Solar / inverters", "25\u201330 / 10\u201315 yr"],
        ]))],
    notes="Set the economic frame: reliability is a profit lever in both directions. A BMS in a car (8 yr) and in solar (30 yr) are different engineering problems.",
),
# ---------------------------------------------------------------- S17 weakest component
dict(
    kind="content", tag="Reliability & lifetime testing", headline="Lifetime = the weakest component",
    left=[("bullets", [
        (0, [R("A product dies with its "), R("least reliable component", bold=True, color=ORANGE)]),
        (0, [R("Four 15-year components + one 2-year part \u2192 a "), R("2-year product", bold=True)]),
        (0, [R("Escapes: the component is "), R("replaceable, redundant", bold=True), R(", or has another designed mitigation")]),
        (0, [R("How do we verify the failures-over-time curve hits our target?")]),
    ])],
    right=[("image", dict(path="fig_lifetime.png", caption="The minimum of component lifetimes sets the product lifetime.")),
           ("gap", 8),
           ("note", [R("Waiting to find out: 4\u20138 yr for a phone, 8 yr for a car, 15 yr for a gas range. Too long!", size=12, color=ORANGE, bold=True)])],
    notes="Obviously we cannot wait a lifetime to learn the lifetime. That impossibility is the entry point for accelerated testing.",
),
# ---------------------------------------------------------------- S18 emulate aging
dict(
    kind="content", tag="Reliability & lifetime testing", headline="Emulating aging with temperature",
    left=[("bullets", [
        (0, [R("Sugar dissolves faster in warm water: "), R("chemical reactions run faster at higher temperature", bold=True)]),
        (0, [R("If aging is caused by chemical reactions \u21d2 temperature accelerates aging")]),
        (0, [R("So "), R("bake the product at elevated temperature", bold=True, color=ORANGE), R(" to emulate years of aging in weeks")]),
        (0, [R("The "), R("Arrhenius equation"), R(" quantifies exactly how much acceleration:")]),
        (0, [R("k = A \u00b7 e", bold=True), R(" \u2212 E\u2090 ⁄ k\u1d47T", bold=True, sup=True)]),
        (0, [R("This is the premise behind all accelerated lifetime testing", color=MUTE)]),
    ])],
    right=[("image", dict(path="fig_arrhenius.png", caption="Reaction rate k vs. temperature (Arrhenius, illustrative)."))],
    notes="The tea-vs-ice-water intuition first, then the equation. Temperature is the accelerator we can control in a thermal chamber.",
),
# ---------------------------------------------------------------- S19 arrhenius
dict(
    kind="content", tag="Reliability & lifetime testing", headline="The Arrhenius equation, term by term",
    left=[("bullets", [
        (0, [R("k", bold=True), R(" \u2014 rate constant: how fast the (aging) process proceeds")]),
        (0, [R("A", bold=True), R(" \u2014 pre-exponential factor: collisions per second resulting in reaction; experimentally fit; "), R("not needed for ALT", bold=True)]),
        (0, [R("E", bold=True), R("a", sub=True, bold=True), R(" \u2014 activation energy [eV]: "), R("specific to each failure mechanism", bold=True), R(" (typ. 0.7 eV)")]),
        (0, [R("k", bold=True), R("B", sub=True, bold=True), R(" \u2014 Boltzmann constant = "), R("8.62\u00d710", bold=True), R("\u22125", sup=True, bold=True), R(" eV/K", bold=True)]),
        (0, [R("T", bold=True), R(" \u2014 absolute temperature in "), R("Kelvin", bold=True)]),
        (0, [R("Conceptually: effective collisions \u221d molecules above a threshold energy", color=MUTE)]),
    ])],
    right=[("card", dict(
        title="Mind the notation",
        body=[R("k (rate constant) and k\u1d47 (Boltzmann constant) are different quantities that share a symbol family. Mixing them up ruins your bake time.", size=15, color=NAVY)],
        who=None,
    )), ("gap", 14),
        ("note", [R("Rate \u2194 time are inverses: if the rate doubles, the emulated time halves.", size=12, color=ORANGE, bold=True)])],
    notes="Engineers work in eV (8.62e-5 eV/K); chemists use R = 8.314 J/mol\u00b7K and adjust Ea units accordingly.",
),
# ---------------------------------------------------------------- S20 acceleration factor
dict(
    kind="content", tag="Reliability & lifetime testing", headline="Deriving the acceleration factor",
    left=[("bullets", [
        (0, [R("Same failure mechanism at two temperatures: write k"), R("app", sub=True), R(" and k"), R("bake", sub=True), R(" \u2014 "), R("A cancels out", bold=True, color=ORANGE)]),
        (0, [R("AF", bold=True), R(" = k"), R("bake", sub=True), R(" / k"), R("app", sub=True), R(" = t"), R("app", sub=True), R(" / t"), R("bake", sub=True)]),
        (0, [R("AF = exp[ (E", bold=True), R("a", sub=True, bold=True), R(" / k", bold=True), R("B", sub=True, bold=True), R(") \u00d7 ( 1/T", bold=True), R("app", sub=True, bold=True), R(" \u2212 1/T", bold=True), R("bake", sub=True, bold=True), R(" ) ]", bold=True)]),
        (0, [R("Inputs: E"), R("a", sub=True), R(" (mechanism),  T"), R("app", sub=True), R(" (mission profile!),  T"), R("bake", sub=True), R(" (chamber),  t"), R("app", sub=True), R(" (lifetime hours)")]),
        (0, [R("t"), R("bake", sub=True), R(" = t"), R("app", sub=True), R(" / AF  \u2014 "), R("hotter bake \u21d2 shorter test", bold=True)]),
    ])],
    right=[("card", dict(
        title="Worked example (carried forward)",
        body=[R("Product: 15-year lifetime, used 2 h/day\n\u2192 t\u2090\u209a\u209a = 2 \u00d7 365.25 \u00d7 15 = 12,000 operating hours\nAverage application temperature T\u2090\u209a\u209a = 87 \u00b0C\nQuestion: how hot, and how long, do we bake?", size=14.5, color=NAVY)],
        who=None,
    ))],
    notes="The derivation is 3 lines of algebra; the result is the industry's everyday tool. Emphasize AF>1 \u2014 the oven ages the product AF times faster.",
),
# ---------------------------------------------------------------- S21 worked example table
dict(
    kind="content", tag="Reliability & lifetime testing", headline="Worked example \u2014 the AEC-Q100 case",
    left=[("table", dict(title="t\u2090\u209a\u209a = 12,000 h \u00b7 T\u2090\u209a\u209a = 87 \u00b0C \u00b7 E\u2090 = 0.7 eV", widths=[1.85, 1.75, 1.5],
        header=["T_bake", "t_bake", "Speed-up"],
        rows=[
            ["87 \u00b0C (360 K)", "12,000 h", "1\u00d7"],
            ["95 \u00b0C (368 K)", "7,353 h", "1.6\u00d7"],
            ["105 \u00b0C (378 K)", "4,104 h", "2.9\u00d7"],
            ["115 \u00b0C (388 K)", "2,361 h", "5.1\u00d7"],
            ["125 \u00b0C (398 K)", "1,396 h", "8.6\u00d7"],
        ]))],
    right=[("bullets", [
        (0, [R("Same application assumptions and activation energy as the "), R("AEC-Q100 (REV-J)", bold=True), R(" example \u2014 similar result")]),
        (0, [R("1000 h (\u2248 42 days)"), R(" is a common total bake time", color=MUTE)]),
        (0, [R("Bake "), R("many units", bold=True), R("; chamber may pause every few days to check for failures")]),
        (0, [R("AEC-Q100: integrated circuits \u00b7 AEC-Q200: passive components", color=MUTE)]),
        (0, [R("Accelerated lifetime testing on Arrhenius is "), R("widespread industry practice", bold=True, color=ORANGE)]),
    ])],
    notes="Walk the table: each +10 \u00b0C roughly halves the time. 125 \u00b0C for ~1400 h (58 days) formats the mental model for mission profiles.",
),
# ---------------------------------------------------------------- S22 question approach
dict(
    kind="content", tag="Reliability & lifetime testing", headline="Let's question the approach: E\u2090 = 0.7 eV?",
    left=[("table", dict(title="Activation energies for semiconductor failure mechanisms (Kececioglu & Sun 1997 / Jensen & Peterson 1982)", widths=[3.2, 1.3],
        header=["Mechanism", "E\u2090 (eV)"],
        rows=[
            ["Corrosion (chemical, galvanic)", "0.3 \u2013 0.6"],
            ["Electromigration", "0.5 \u2013 1.2"],
            ["AEC-Q100 \u201ctypical\u201d", "0.7"],
            ["Si oxide / Si-SiO\u2082 charge (MOS)", "1.2 \u2013 1.35"],
            ["Metallization / Al-Au intermetallic", "1.3 \u2013 1.4"],
        ]))],
    right=[("bullets", [
        (0, [R("\u201cEverybody does it. But is it right?\u201d", italic=True)]),
        (0, [R("0.7 eV is a "), R("rough assumption", bold=True, color=ORANGE), R(" \u2014 actual E"), R("a", sub=True), R(" depends on the failure mechanism")]),
        (0, [R("Same 125 \u00b0C bake for the worked example:")]),
        (1, [R("E"), R("a", sub=True), R(" = 0.3 eV \u2192 "), R("199 days", bold=True), R(" needed")]),
        (1, [R("E"), R("a", sub=True), R(" = 1.1 eV \u2192 "), R("17 days", bold=True), R(" suffice")]),
        (0, [R("An 11\u00d7 spread! "), R("Imperfect but widespread", bold=True), R(": a compromise between rigor and practicality")]),
    ])],
    notes="Intellectual honesty slide: the standard method is an approximation. Knowing Ea for the dominant mechanism improves fidelity a lot.",
),
# ---------------------------------------------------------------- S23 mission profiles
dict(
    kind="content", tag="Reliability & lifetime testing", headline="Mission profile \u2014 what will the product actually see?",
    cards3=[
        dict(title="Car BMS", lines=[
            ("8 yr", True), ("10 h/day", False), ("2 h driving + 8 h charging", False),
            ("T\u2090\u209a\u209a = 40 \u00b0C", False), ("t\u2090\u209a\u209a = 29,220 h", True)]),
        dict(title="Toy BMS", lines=[
            ("5 yr", True), ("4 h/day", False), ("play + idle", False),
            ("T\u2090\u209a\u209a = 25 \u00b0C", False), ("t\u2090\u209a\u209a = 7,305 h", True)]),
        dict(title="Solar backup BMS", lines=[
            ("30 yr", True), ("16 h/day", False), ("12 h charge + 4 h discharge", False),
            ("T\u2090\u209a\u209a = 40 \u00b0C", False), ("t\u2090\u209a\u209a = 175,320 h", True)]),
    ],
    left=[("note", [R("Mission profile = the collection of relevant environmental and functional loads a component is exposed to during its use lifetime \u2014 i.e. customer-specific lifetime requirements.", size=11.5, color=MUTE, italic=True)])],
    bottom_strip=[R("Caveat: some circuits are always connected to the cells \u2014 always powered. Exposure then runs 24 h/day: Car \u2192 70,128 h \u00b7 Solar \u2192 262,980 h.", size=12.5, color=NAVY, bold=True)],
    notes="Duration and average temperature are the two numbers that feed the Arrhenius math. 'Operating' may mean exposed to voltage, not switching.",
),
# ---------------------------------------------------------------- S24 profile to bake
dict(
    kind="content", tag="Reliability & lifetime testing", headline="From mission profile to bake time",
    left=[("table", dict(title="T_bake = 125 \u00b0C \u00b7 E\u2090 = 0.7 eV", widths=[2.4, 1.6, 1.45],
        header=["Profile", "t\u2090\u209a\u209a (h)", "t_bake"],
        rows=[
            ["Course example (87 \u00b0C)", "12,000", "58.2 days"],
            ["Toy BMS (25 \u00b0C)", "7,305", "0.3 days"],
            ["Car BMS (40 \u00b0C)", "29,220", "4.8 days"],
            ["Solar backup (40 \u00b0C)", "175,320", "28.8 days"],
            [u"\u2014 same, baked 85 \u00b0C", "175,320", "281.2 days"],
        ]))],
    right=[("bullets", [
        (0, [R("All four profiles bake in "), R("< 40 days", bold=True, color=ORANGE), R(" at 125 \u00b0C \u2014 practical test plans")]),
        (0, [R("Baking at 85 \u00b0C instead: course example \u2192 "), R("567 days", bold=True, color=ORANGE), R(", solar \u2192 281 days \u2014 "), R("impractical", bold=True)]),
        (0, [R("Choose "), R("125 \u00b0C-rated components", bold=True, color=ORANGE), R(" so the bake can run hot enough")]),
        (0, [R("85 \u00b0C-rated chips can deliver worse field reliability in practice \u2014 the design techniques that raise max operating temperature also improve reliability", color=MUTE)]),
    ])],
    notes="The bake temperature choice is a component-selection decision. Rate the design for the chamber, not just for the field.",
),
# ---------------------------------------------------------------- S25 tapp sensitivity
dict(
    kind="content", tag="Reliability & lifetime testing", headline="T\u2090\u209a\u209a accuracy dominates the result",
    left=[("bullets", [
        (0, [R("Solar backup BMS: same 30-yr product, same 125 \u00b0C chamber \u2014 "), R("only the assumed average temperature changes", bold=True)]),
        (0, [R("T"), R("app", sub=True), R(" = 40 \u00b0C \u2192 "), R("28.8 days", bold=True), R(";  T"), R("app", sub=True), R(" = 87 \u00b0C \u2192 "), R("850 days", bold=True, color=ORANGE), R(" \u2014 a 29\u00d7 spread!")]),
        (0, [R("Too optimistic (cool) \u21d2 test too short \u21d2 "), R("invalid qualification", bold=True)]),
        (0, [R("Too conservative (hot) \u21d2 test impossible \u2192 no product ships")]),
        (0, [R("\u21d2 Build the mission profile from "), R("real heat sources and real climate data", bold=True, color=ORANGE)]),
    ])],
    right=[("image", dict(path="fig_tapp_sensitivity.png", caption="Required bake time vs. assumed T\u2090\u209a\u209a (solar profile, 125 \u00b0C bake, E\u2090 = 0.7 eV)."))],
    notes="This is the single most important sensitivity in the method. The refined 45 \u00b0C profile lands at 43 days \u2014 inside a normal qualification budget.",
),
# ---------------------------------------------------------------- S26 building profile
dict(
    kind="content", tag="Reliability & lifetime testing", headline="Building a real BMS mission profile",
    left=[("bullets", [
        (0, [R("Heat sources on the BMS PCB (solar backup example):")]),
        (1, [R("sensing ASICs + MCU + support circuits \u2014 modest, but always on")]),
        (1, [R("balancing: 13 ch \u00d7 3.6 V \u00d7 150 mA "), R("\u2248 7 W", bold=True), R(" \u2014 short duration")]),
        (1, [R("power stage: 8 kW @ 97.5% efficiency \u2192 "), R("~200 W dissipated", bold=True), R(" (Powerwall-class)")]),
        (0, [R("Ambient: ~35 \u00b0C daytime where solar is used; components up to "), R("~40 \u00b0C above ambient", bold=True)]),
        (0, [R("First estimate: 75 \u00b0C \u2192 refined with daily cycle + Phoenix weather data: "), R("T"), R("app", sub=True, bold=True), R(" \u2248 45 \u00b0C average", bold=True, color=ORANGE)]),
        (0, [R("Corrected test: "), R("43.4 days at 125 \u00b0C bake", bold=True), R(" \u2014 fine with 125 \u00b0C-rated components")]),
    ])],
    right=[("image", dict(path="fig_mission_profile.png", caption="Daily temperature cycle: ambient + self-heating (inspired by Phoenix, July weather data)."))],
    notes="Walk the logic: inventory dissipation, take real ambient data, average over the daily cycle. The 75\u219245 \u00b0C correction moved the test from 136 to 43 days.",
),
# ---------------------------------------------------------------- S27 test flow
dict(
    kind="content", tag="Reliability & lifetime testing", headline="The reliability test flow",
    left=[("bullets", [
        (0, [R("Iterate "), R("design \u2192 test \u2192 bake \u2192 retest", bold=True), R(" until "), R("zero failures after bake", bold=True, color=ORANGE)]),
        (0, [R("Investigate "), R("failures and large parameter shifts", bold=True), R(" \u2014 both point at weak spots")]),
        (0, [R("Pre-Qual"), R(": few units, partial function set, check every few days \u2014 "), R("run it as early as possible", bold=True)]),
        (0, [R("Qual"), R(": many units, full function set, ~40-day bakes")]),
        (0, [R("Each loop costs ~40 days \u2014 get v1 close before entering the chamber", color=MUTE)]),
    ])],
    right=[("image", dict(path="fig_test_flow.png", caption="Pre-Qual and Qual loops (course overview, condensed)."))],
    notes="Emphasize the automated tester: you can't bake-and-retest dozens of units by hand. Test infrastructure is part of the product development.",
),
# ---------------------------------------------------------------- S28 design for reliability
dict(
    kind="content", tag="Reliability & lifetime testing", headline="Design for test & reliability",
    left=[("bullets", [
        (0, [R("Use "), R("AEC-Q100 / AEC-Q200 components", bold=True, color=ORANGE), R(" even in non-automotive long-life applications")]),
        (0, [R("Choose "), R("higher-temperature rated parts", bold=True), R(" (e.g. 125 \u00b0C) for lower-temperature but long-life applications")]),
        (0, [R("Run "), R("pre-qual early", bold=True), R(", as soon as hardware exists")]),
        (0, [R("Consider "), R("self-heating and thermal design", bold=True), R(" early:")]),
        (1, [R("large ground planes for the hottest components")]),
        (1, [R("thicker copper for the ground plane")]),
        (0, [R("Plan the "), R("automated tester", bold=True), R(" (fixture, test points, logging) alongside the product")]),
    ])],
    right=[("card", dict(
        title="Rule of thumb",
        body=[R("The techniques that raise the maximum operating temperature are the same ones that improve long-term reliability. Rating for 125 \u00b0C buys you both.", size=15.5, color=NAVY)],
        who=None,
    ))],
    notes="Close part 2 with actionable design guidance \u2014 these are cheap early and expensive late.",
),
# ---------------------------------------------------------------- S29 takeaways
dict(
    kind="content", tag="Summary", headline="Key takeaways",
    left=[("bullets", [
        (0, [R("Part 1 \u2014 Cells", bold=True, color=ORANGE, size=16)]),
        (1, [R("OCV = f(SOC): ground truth for SOC estimation; temperature & hysteresis perturb it")]),
        (1, [R("V"), R("TERM", sub=True), R(" = OCV \u2212 I\u00b7R"), R("0", sub=True), R(" \u2014 instant drop")]),
        (1, [R("Add 1\u20132 RC pairs for the time-dependent response")]),
        (1, [R("Aging \u2191 with time, temperature, current, SOC \u2014 hurts capacity AND impedance")]),
    ])],
    right=[("bullets", [
        (0, [R("Part 2 \u2014 Reliability", bold=True, color=ORANGE, size=16)]),
        (1, [R("Product lifetime = weakest component \u2014 unless replaceable or redundant")]),
        (1, [R("Temperature accelerates aging; Arrhenius quantifies it")]),
        (1, [R("AF = exp[(E"), R("a", sub=True), R("/k"), R("B", sub=True), R(")\u00b7(1/T"), R("app", sub=True), R("\u22121/T"), R("bake", sub=True), R(")];  E"), R("a", sub=True), R(" \u2248 0.7 eV is a practical compromise")]),
        (1, [R("Mission-profile temperature drives test time \u2014 iterate bake & retest until zero failures")]),
    ])],
    notes="One-slide summary to leave on screen during questions.",
),
# ---------------------------------------------------------------- S30 references
dict(
    kind="content", tag="References", headline="Sources & further learning",
    left=[("bullets", [
        (0, [R("Ania's BMS Course", bold=True), R(" (Ania Mitros, PhD) \u2014 ofb.net/~ania/teaching/BMS-course")]),
        (0, [R("Lecture videos:")]),
        (1, [R("Battery Cell Behaviors and Models \u2014 youtu.be/4e63NhYc5Mo")]),
        (1, [R("Reliability part 1 \u2014 youtu.be/fYD-VTKtOMA \u00b7 part 2 \u2014 youtu.be/vxBneEeP9S4")]),
        (0, [R("Slide PDFs in this repository: Mitros-BMS-cell-behaviors.pdf \u00b7 Mitros-BMS-Reliability.pdf", color=MUTE)]),
        (0, [R("Course material \u00a9 Ania Mitros, PhD \u2014 compiled here for internal educational use.", italic=True, color=MUTE)]),
    ])],
    right=[("bullets", [
        (0, [R("Cited data & studies", bold=True)]),
        (1, [R("Zhang 2018, doi:10.3390/en11092408 (OCV curves)")]),
        (1, [R("Ovejas 2019, doi:10.1038/s41598-019-51474-5 (hysteresis)")]),
        (1, [R("Keil 2016, doi:10.1149/2.0411609jes (calendar aging)")]),
        (1, [R("Xia 2021, doi:10.1016/j.dib.2021.107727 (cycle aging)")]),
        (1, [R("Kollmeyer pulse-test dataset, Mendeley Data")]),
        (1, [R("AEC-Q100 / AEC-Q200 \u2014 aecouncil.com")]),
        (0, [R("Go deeper: Prof. Gregory Plett \u2014 UCCS ECE5720 & Coursera BMS specialization (software/modeling)", color=MUTE)]),
    ])],
    notes="Point colleagues to the full lectures \u2014 this deck is a digest, the videos go further.",
),
# ---------------------------------------------------------------- closing
dict(
    kind="closing", title="Thank you!", subtitle="Questions & discussion",
    foot="Prepared from Dr. Ania's BMS Course \u2014 ofb.net/~ania/teaching/BMS-course",
),
]
