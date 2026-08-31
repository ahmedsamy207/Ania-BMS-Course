#!/usr/bin/env python3
"""Generate brand-styled figures for the AVESTA BMS course presentation.
Palette & typography follow Presentation_Template.pptx (AVESTA branding).
All curves are schematic illustrations of the concepts in Dr. Ania Mitros' BMS course.
"""
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyArrowPatch, Rectangle, Circle
import os

NAVY   = "#071230"
NAVY2  = "#121831"
ORANGE = "#FF4904"
ORANGE2= "#F36023"
GRAY   = "#C1C4CA"
LGRAY  = "#E9E9E9"
MGRAY  = "#8A8F98"
WHITE  = "#FFFFFF"

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets")
os.makedirs(OUT, exist_ok=True)

plt.rcParams.update({
    "font.family": "DejaVu Sans",
    "font.size": 11,
    "axes.edgecolor": GRAY,
    "axes.linewidth": 1.0,
    "axes.labelcolor": NAVY,
    "xtick.color": NAVY,
    "ytick.color": NAVY,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "savefig.facecolor": "white",
})

def style_ax(ax, xgrid=False, ygrid=True):
    for s in ("top", "right"):
        ax.spines[s].set_visible(False)
    if ygrid:
        ax.grid(axis="y", color=LGRAY, lw=0.9, zorder=0)
    if xgrid:
        ax.grid(axis="x", color=LGRAY, lw=0.9, zorder=0)
    ax.set_axisbelow(True)

def save(fig, name):
    fig.savefig(os.path.join(OUT, name), dpi=200, bbox_inches="tight", pad_inches=0.06)
    plt.close(fig)
    print("saved", name)

# ---------------------------------------------------------------- 1. OCV vs SOC
fig, ax = plt.subplots(figsize=(5.6, 3.4))
soc = np.linspace(0, 100, 400)
ocv = 3.0 + 1.3 / (1 + np.exp(-(soc - 55) / 13)) + 0.35 * np.exp((soc - 100) / 25) - 0.25 * np.exp(-soc / 18)
ax.plot(soc, ocv, color=ORANGE, lw=3, zorder=3)
style_ax(ax)
ax.set_xlabel("State of Charge  SOC (%)", fontsize=11)
ax.set_ylabel("Open Circuit Voltage  OCV (V)", fontsize=11)
ax.set_xlim(0, 100); ax.set_ylim(ocv.min() - 0.1, ocv.max() + 0.2)
ax.annotate("one voltage ↔ one SOC\n⇒ ground truth for SOC estimation",
            xy=(55, ocv[220]), xytext=(13, ocv.max() + 0.02),
            fontsize=10.5, color=NAVY, ha="left",
            arrowprops=dict(arrowstyle="-|>", color=NAVY, lw=1.2))
save(fig, "fig_ocv_soc.png")

# ---------------------------------------------------------------- 2. OCV hysteresis
fig, ax = plt.subplots(figsize=(5.6, 3.4))
base = 3.2 + 1.1 / (1 + np.exp(-(soc - 50) / 14))
chg = base + 0.07 + 0.05 * np.exp(-soc / 30)
dis = base - 0.07 - 0.05 * np.exp(-(100 - soc) / 30)
ax.plot(soc, chg, color=ORANGE, lw=3, label="charge", zorder=3)
ax.plot(soc, dis, color=NAVY, lw=3, label="discharge", zorder=3)
style_ax(ax)
ax.set_xlabel("State of Charge  SOC (%)", fontsize=11)
ax.set_ylabel("OCV (V)", fontsize=11)
ax.set_xlim(0, 100)
ax.legend(frameon=False, loc="lower right", fontsize=10.5)
ax.annotate("", xy=(50, chg[200] - 0.005), xytext=(50, dis[200] + 0.005),
            arrowprops=dict(arrowstyle="<|-|>", color=MGRAY, lw=1.3))
ax.text(52.5, base[200] + 0.02, "hysteresis\ngap", fontsize=10, color=MGRAY, va="center")
ax.text(2, chg.max() + 0.02, "NMC cell (schematic, cf. Ovejas 2019)", fontsize=9.5, color=MGRAY)
save(fig, "fig_hysteresis.png")

# ---------------------------------------------------------------- 3. IR drop schematic
fig, ax = plt.subplots(figsize=(7.6, 3.1))
ax.set_xlim(0, 10); ax.set_ylim(0, 4.2); ax.axis("off")
# OCV source
ax.add_patch(Circle((1.5, 2.1), 0.75, fill=False, ec=NAVY, lw=2))
ax.text(1.5, 2.42, "+", ha="center", fontsize=13, color=NAVY)
ax.text(1.5, 1.75, "−", ha="center", fontsize=13, color=NAVY)
ax.text(1.5, 0.75, "OCV = 4.2 V", ha="center", fontsize=11, color=NAVY, weight="bold")
# wire to resistor
ax.plot([2.25, 4.1], [2.1, 2.1], color=NAVY, lw=2)
# R0 resistor box
ax.add_patch(Rectangle((4.1, 1.75), 2.0, 0.7, fill=False, ec=ORANGE, lw=2.2))
ax.text(5.1, 2.1, "R$_0$ = 15 mΩ", ha="center", va="center", fontsize=11.5, color=ORANGE, weight="bold")
ax.text(5.1, 1.25, "I·R drop = 9 A × 15 mΩ = 0.135 V", ha="center", fontsize=10, color=ORANGE)
# wire to terminals
ax.plot([6.1, 7.3], [2.1, 2.1], color=NAVY, lw=2)
ax.plot([7.3, 7.3], [2.1, 1.2], color=NAVY, lw=2)
# load arrow
ax.add_patch(Rectangle((6.7, 0.35), 1.2, 0.85, fill=False, ec=NAVY, lw=2))
ax.text(7.3, 0.78, "LOAD\n9 A", ha="center", va="center", fontsize=9.5, color=NAVY)
# return path
ax.plot([1.5, 1.5], [1.35, -0.0], color=NAVY, lw=2)
ax.plot([1.5, 6.7], [-0.0, -0.0], color=NAVY, lw=2)
ax.plot([6.7, 6.7], [-0.0, 0.35], color=NAVY, lw=2)
# terminal voltage callout
ax.text(8.35, 2.1, "Terminal voltage\nV$_{TERM}$ = OCV − I·R$_0$\n= 4.200 − 0.135\n= 4.065 V",
        fontsize=11.5, color=NAVY, va="center",
        bbox=dict(boxstyle="round,pad=0.5", fc=LGRAY, ec="none"))
ax.set_ylim(-0.35, 4.2)
save(fig, "fig_ir_drop.png")

# ---------------------------------------------------------------- 4. pulse response
fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(5.9, 4.3), sharex=True,
                               gridspec_kw=dict(hspace=0.32))
t = np.linspace(0, 100, 2000)
I = np.where((t >= 20) & (t < 45), 9.0, 0.0)
ax1.plot(t, I, color=NAVY, lw=2.2)
style_ax(ax1, ygrid=False)
ax1.set_ylabel("Current (A)", fontsize=10.5)
ax1.set_ylim(-1, 11); ax1.set_yticks([0, 9])
ax1.text(50, 8.2, "current pulse", fontsize=10, color=NAVY)
# voltage response: instant IR step + exponential sag while loaded
V = np.full_like(t, 4.200)
mask = (t >= 20) & (t < 45)
tt = t[mask] - 20
V[mask] = 4.200 - 0.135 - 0.075 * (1 - np.exp(-tt / 8))
mask2 = t >= 45
tt2 = t[mask2] - 45
V[mask2] = 4.200 - 0.075 * (1 - np.exp(-25 / 8)) * np.exp(-tt2 / 8)
ax2.plot(t, V, color=ORANGE, lw=2.6, zorder=3)
ax2.axhline(4.200, color=MGRAY, lw=1, ls=(0, (4, 3)))
ax2.text(70, 4.208, "OCV", fontsize=10, color=MGRAY)
style_ax(ax2, ygrid=False)
ax2.set_xlabel("time (s)", fontsize=10.5)
ax2.set_ylabel("Cell voltage (V)", fontsize=10.5)
ax2.set_ylim(3.92, 4.28)
# annotations
ax2.annotate("instant step:\nI·R$_0$ drop", xy=(21.5, 4.06), xytext=(2.5, 3.985),
             fontsize=9.5, color=NAVY, arrowprops=dict(arrowstyle="-|>", color=NAVY, lw=1.1))
ax2.annotate("slow relaxation:\ndepolarization (R$_1$·C$_1$)",
             xy=(44, 3.955), xytext=(56, 3.955), fontsize=9.5, color=NAVY,
             arrowprops=dict(arrowstyle="-|>", color=NAVY, lw=1.1))
save(fig, "fig_pulse_response.png")

# ---------------------------------------------------------------- 5. equivalent circuit models
fig, axes = plt.subplots(1, 2, figsize=(7.9, 3.0))

def wire(ax, xs, ys, lw=1.8, color=NAVY):
    ax.plot(xs, ys, color=color, lw=lw, solid_capstyle="round")

def source(ax, x, y):
    ax.add_patch(Circle((x, y), 0.68, fill=False, ec=NAVY, lw=1.8))
    ax.text(x, y + 0.34, "+", ha="center", fontsize=11, color=NAVY)
    ax.text(x, y - 0.42, "\u2212", ha="center", fontsize=12, color=NAVY)
    ax.text(x, y - 1.35, "OCV", ha="center", fontsize=10.5, color=NAVY, weight="bold")

def rbox(ax, x, y, w, label, color):
    ax.add_patch(Rectangle((x, y - 0.28), w, 0.56, fill=False, ec=color, lw=2))
    ax.text(x + w / 2, y, label, ha="center", va="center", fontsize=10.5,
            color=color, weight="bold")

# ---- left: R-int model
ax = axes[0]
ax.set_xlim(0, 10); ax.set_ylim(-1.0, 4.6); ax.axis("off")
source(ax, 1.3, 2.2)
wire(ax, [1.98, 2.7], [2.2, 2.2])
rbox(ax, 2.7, 2.2, 1.6, "R$_0$", ORANGE)
wire(ax, [4.3, 5.6], [2.2, 2.2])
ax.plot([5.6], [2.2], marker="o", ms=5.5, color=NAVY)
ax.text(6.0, 2.2, "+", fontsize=12, color=NAVY, va="center")
ax.text(6.55, 2.2, "V$_{TERM}$", fontsize=10.5, color=NAVY, va="center")
wire(ax, [1.3, 1.3], [1.52, 0.2])
wire(ax, [1.3, 5.6], [0.2, 0.2])
ax.plot([5.6], [0.2], marker="o", ms=5.5, color=NAVY)
ax.text(6.0, 0.2, "\u2212", fontsize=12, color=NAVY, va="center")
ax.set_title("R-int model\n(instantaneous I\u00b7R drop only)", fontsize=10.5, color=NAVY, pad=6)

# ---- right: Thevenin 1-RC model
ax = axes[1]
ax.set_xlim(0, 10); ax.set_ylim(-1.0, 4.6); ax.axis("off")
source(ax, 1.3, 2.2)
wire(ax, [1.98, 2.7], [2.2, 2.2])
rbox(ax, 2.7, 2.2, 1.6, "R$_0$", ORANGE)
wire(ax, [4.3, 5.0], [2.2, 2.2])
ax.plot([5.0], [2.2], marker="o", ms=4.5, color=NAVY)
# top branch: R1 / bottom branch: C1 — left rail connects both
wire(ax, [5.0, 5.0], [2.2, 3.55])
wire(ax, [5.0, 5.0], [2.2, 1.45])
wire(ax, [5.0, 5.35], [3.55, 3.55])
rbox(ax, 5.35, 3.55, 1.3, "R$_1$", ORANGE2)
wire(ax, [6.65, 7.0], [3.55, 3.55])
# bottom branch: C1
wire(ax, [5.0, 6.0], [1.45, 1.45])
wire(ax, [5.62, 6.38], [1.45, 1.45], color=ORANGE2, lw=3)
wire(ax, [5.62, 6.38], [1.05, 1.05], color=ORANGE2, lw=3)
wire(ax, [6.0, 6.0], [1.05, 0.6], color=NAVY, lw=1.8)
ax.text(6.72, 1.25, "C$_1$", fontsize=10, color=ORANGE2, weight="bold", va="center")
wire(ax, [5.0, 7.0], [0.6, 0.6])
wire(ax, [7.0, 7.0], [3.55, 2.4])
wire(ax, [7.0, 7.0], [0.6, 2.0])
wire(ax, [7.0, 7.6], [2.2, 2.2])
ax.plot([7.0], [2.2], marker="o", ms=4.5, color=NAVY)
ax.plot([7.6], [2.2], marker="o", ms=5.5, color=NAVY)
ax.text(8.0, 2.2, "+", fontsize=12, color=NAVY, va="center")
ax.text(8.55, 2.2, "V$_{TERM}$", fontsize=10.5, color=NAVY, va="center")
wire(ax, [1.3, 1.3], [1.52, 0.2])
wire(ax, [1.3, 7.6], [0.2, 0.2])
wire(ax, [7.6, 7.6], [0.2, 0.3])
ax.plot([7.6], [0.3], marker="o", ms=5.5, color=NAVY)
ax.text(8.0, 0.2, "\u2212", fontsize=12, color=NAVY, va="center")
ax.set_title("Thevenin model: R$_0$ + R$_1$\u2016C$_1$\n(adds time-dependent response)", fontsize=10.5, color=NAVY, pad=6)
fig.text(0.5, -0.06,
         "R$_0$: electrolyte + contact resistance      R$_1$: charge-transfer resistance      C$_1$: double-layer capacitance",
         ha="center", fontsize=10, color=MGRAY)
save(fig, "fig_rc_model.png")

# ---------------------------------------------------------------- 6. aging vs SOC & temperature
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(7.9, 3.2))
t = np.linspace(0, 600, 300)  # days
# left: temperature effect
for T, end, c, ls in ((25, 96, NAVY, "-"), (40, 91, ORANGE2, "-"), (50, 87, ORANGE, "-")):
    loss = (100 - end) * np.sqrt(t / 600)
    ax1.plot(t, 100 - loss, color=c, lw=2.6, label=f"{T} °C")
ax1.set_title("…accelerates with temperature", fontsize=11, color=NAVY)
ax1.set_xlabel("storage time (days)", fontsize=10)
ax1.set_ylabel("remaining capacity (%)", fontsize=10)
ax1.set_ylim(84, 101)
ax1.legend(frameon=False, fontsize=9.5, loc="lower left")
style_ax(ax1)
# right: SOC effect
for s, end, c in ((100, 96, ORANGE), (60, 97.8, ORANGE2), (10, 99.2, NAVY)):
    loss = (100 - end) * np.sqrt(t / 600)
    ax2.plot(t, 100 - loss, color=c, lw=2.6, label=f"{s} % SoC")
ax2.set_title("Aging accelerates with SoC…", fontsize=11, color=NAVY)
ax2.set_xlabel("storage time (days)", fontsize=10)
ax2.set_ylim(84, 101)
ax2.legend(frameon=False, fontsize=9.5, loc="lower left")
style_ax(ax2)
fig.suptitle("Capacity fade of Li-ion cells in storage  (schematic after Keil 2016, NCA/NMC)",
             fontsize=11.5, color=NAVY, y=1.02)
save(fig, "fig_aging.png")

# ---------------------------------------------------------------- 7. lifetime = min(components)
fig, ax = plt.subplots(figsize=(7.4, 2.9))
comps = ["MCU", "Cell-monitor AFE", "Power stage", "Connectors", "Display"]
life = [15, 15, 15, 15, 2]
colors = [NAVY] * 4 + [ORANGE]
bars = ax.barh(comps[::-1], life[::-1], color=colors[::-1], height=0.62, zorder=3)
style_ax(ax, xgrid=True, ygrid=False)
ax.set_xlabel("lifetime (years)", fontsize=10.5)
ax.set_xlim(0, 16.5)
for b, v in zip(bars, life[::-1]):
    ax.text(v + 0.25, b.get_y() + b.get_height() / 2, f"{v} yr", va="center",
            fontsize=10.5, color=NAVY)
ax.axvline(2, color=ORANGE, lw=1.6, ls=(0, (4, 3)), zorder=4)
ax.text(4.3, 0.05, "product lifetime = 2 yr — unless the weak component is\nreplaceable, redundant, or otherwise mitigated by design",
        fontsize=9.8, color=ORANGE, va="center")
ax.tick_params(axis="y", labelsize=10.5)
save(fig, "fig_lifetime.png")

# ---------------------------------------------------------------- 8. Arrhenius k(T)
fig, ax = plt.subplots(figsize=(5.6, 3.3))
T = np.linspace(300, 420, 300)
Ea, kB = 0.7, 8.62e-5
k = np.exp(-Ea / (kB * T))
k = k / k.max()
ax.plot(T - 273.15, k, color=ORANGE, lw=3, zorder=3)
style_ax(ax)
ax.set_xlabel("temperature T (°C)", fontsize=10.5)
ax.set_ylabel("reaction rate  k  (norm.)", fontsize=10.5)
T0 = 360
k0 = np.exp(-Ea / (kB * T0)); k0 /= np.exp(-Ea / (kB * 420))
ax.plot([T0 - 273.15], [k0], marker="o", ms=7, color=NAVY, zorder=4)
ax.annotate("+ΔT ⇒ exponential\nincrease in rate", xy=(T0 - 273.15, k0),
            xytext=(55, 0.55), fontsize=10.5, color=NAVY,
            arrowprops=dict(arrowstyle="-|>", color=NAVY, lw=1.2))
save(fig, "fig_arrhenius.png")

# ---------------------------------------------------------------- 9. Tapp sensitivity (real course numbers)
fig, ax = plt.subplots(figsize=(6.2, 3.5))
tapp = np.array([40, 50, 60, 70, 80, 87])
tbake = np.array([28.8, 64.3, 136.8, 278.2, 543.6, 849.8])
ax.plot(tapp, tbake, color=ORANGE, lw=3, marker="o", ms=6, zorder=3)
ax.plot([45], [43.4], marker="D", ms=8, color=NAVY, zorder=4)
ax.annotate("refined mission profile:\n45 °C ⇒ 43 days", xy=(45.8, 60), xytext=(49, 320),
            fontsize=10, color=NAVY, arrowprops=dict(arrowstyle="-|>", color=NAVY, lw=1.2))
style_ax(ax)
ax.set_xlabel("mission-profile average temperature  T$_{app}$ (°C)", fontsize=10.5)
ax.set_ylabel("required bake time at 125 °C (days)", fontsize=10.5)
ax.set_xlim(35, 92)
save(fig, "fig_tapp_sensitivity.png")

# ---------------------------------------------------------------- 10. mission profile day cycle
fig, ax = plt.subplots(figsize=(6.6, 3.3))
h = np.linspace(0, 24, 1200)
amb = 27 + 9 * np.sin((h - 9) / 24 * 2 * np.pi)          # ambient 18..36 \u00b0C

def bump(hh, c, w, amp):
    # smooth raised-cosine activity bump centred at c with half-width w
    x = np.clip((hh - (c - w)) / (2 * w), 0, 1)
    return amp * np.sin(np.pi * x) ** 2

activity = bump(h, 10.5, 4.5, 1.0) + bump(h, 19, 2.2, 0.75)
Te = amb + 34 * activity
ax.fill_between(h, 0, amb, color=LGRAY, alpha=0.65, label="ambient (Phoenix, July)")
ax.plot(h, Te, color=ORANGE, lw=2.8, label="electronics temperature", zorder=3)
ax.axhline(45, color=NAVY, lw=1.6, ls=(0, (4, 3)))
ax.text(0.4, 46.5, "T$_{app}$ = 45 \u00b0C average", fontsize=10.5, color=NAVY)
ax.axvspan(6, 15, color=ORANGE2, alpha=0.10)
ax.axvspan(17, 21, color=NAVY, alpha=0.08)
ax.text(10.5, 8, "charge\n(day)", ha="center", fontsize=9.5, color=ORANGE2)
ax.text(19, 8, "discharge\n(evening)", ha="center", fontsize=9.5, color=NAVY)
style_ax(ax)
ax.set_xlabel("hour of day", fontsize=10.5)
ax.set_ylabel("temperature (\u00b0C)", fontsize=10.5)
ax.set_xlim(0, 24); ax.set_ylim(0, 82)
ax.set_xticks([0, 6, 12, 18, 24])
ax.legend(frameon=False, fontsize=9.5, loc="upper right")
save(fig, "fig_mission_profile.png")

# ---------------------------------------------------------------- 11. reliability test flow
fig, ax = plt.subplots(figsize=(9.2, 3.6))
ax.set_xlim(0, 100); ax.set_ylim(0, 44); ax.axis("off")

def box(x, y, w, h, text, fc="white", ec=NAVY, tc=NAVY, lw=1.6, fs=9.6, bold=False):
    ax.add_patch(Rectangle((x, y), w, h, fc=fc, ec=ec, lw=lw, zorder=3))
    ax.text(x + w / 2, y + h / 2, text, ha="center", va="center", fontsize=fs,
            color=tc, zorder=4, weight="bold" if bold else "normal")

def arrow(x1, y1, x2, y2, color=NAVY, lw=1.6, dashed=False):
    ax.add_patch(FancyArrowPatch((x1, y1), (x2, y2), arrowstyle="-|>",
                                 mutation_scale=12, color=color, lw=lw, zorder=2,
                                 linestyle=(0, (4, 3)) if dashed else "solid"))

def path(points, color=NAVY, lw=1.6, dashed=False, arrow_end=True):
    xs, ys = zip(*points)
    ax.plot(xs[:-1], ys[:-1], color=color, lw=lw, zorder=2,
            linestyle=(0, (4, 3)) if dashed else "solid")
    if arrow_end:
        ax.add_patch(FancyArrowPatch((xs[-2], ys[-2]), (xs[-1], ys[-1]),
                                     arrowstyle="-|>", mutation_scale=12,
                                     color=color, lw=lw, zorder=2,
                                     linestyle=(0, (4, 3)) if dashed else "solid"))

H = 8
# ---- row 1
y1 = 33
box(1,  y1, 12, H, "Design &\nbuild  v1")
box(17, y1, 12, H, "Test function\n(v1, manual)")
box(33, y1, 13, H, "Implement\nautomated tester")
box(50, y1, 12, H, "Test many\nunits (v1)")
for x1, x2 in ((13, 17), (29, 33), (46, 50)):
    arrow(x1, y1 + H / 2, x2, y1 + H / 2)
# ---- row 2
y2 = 18.5
box(50, y2, 12, H, "BAKE\n~40 days", fc=ORANGE, ec=ORANGE, tc="white", bold=True)
box(66, y2, 12, H, "Retest\nbaked units")
box(82, y2, 13, H, "Evaluate failures\n& large shifts", ec=ORANGE, lw=2)
arrow(56, y1, 56, y2 + H + 0.4)            # test many -> bake (down)
arrow(62, y2 + H / 2, 66, y2 + H / 2)      # bake -> retest
arrow(78, y2 + H / 2, 82, y2 + H / 2)      # retest -> evaluate
# ---- row 3
y3 = 4
box(24, y3, 14, H, "Build  v2\n(address failures)")
box(42, y3, 50, H, "Repeat until ZERO failures \u2192 RELEASE",
    fc=NAVY, ec=NAVY, tc="white", bold=True, fs=10)
# evaluate -> (fail) build v2, corridor at y=14.5
path([(88.5, y2), (88.5, 14.5), (31, 14.5), (31, y3 + H + 0.4)], color=ORANGE)
ax.text(60, 15.7, "failures", fontsize=9, color=ORANGE, ha="center")
# build v2 -> back up to "test many units": corridor y=30
path([(31, y3 + H), (31, 30), (52.5, 30), (52.5, y1 - 0.4)], color=NAVY)
ax.text(40, 28.2, "test v2, bake again", fontsize=8.5, color=NAVY, ha="center")
# evaluate -> (pass) release: dashed, corridor x=97.5
path([(95, y2 + H / 2), (97.5, y2 + H / 2), (97.5, y3 + H / 2), (92.5, y3 + H / 2)],
     color=MGRAY, dashed=True)
ax.text(98, 27.5, "pass\n(0 failures)", fontsize=8.5, color=MGRAY, ha="right")
fig.text(0.5, -0.04,
         "Pre-Qual: few units \u00b7 sample of functions \u00b7 check every few days      |      Qual: many units \u00b7 full functions \u00b7 ~40-day bakes",
         ha="center", fontsize=9.8, color=MGRAY)
save(fig, "fig_test_flow.png")

print("All figures generated in", OUT)
