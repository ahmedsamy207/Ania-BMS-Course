# BMS Course Presentation (AVESTA template)

`../BMS-Course-Presentation-AVESTA.pptx` — the finished 33-slide deck covering the two
topics of Dr. Ania Mitros' BMS course, styled with the AVESTA theme from
`../Presentation_Template.pptx` (orange `#FF4904` / navy `#071230` / gray `#E9E9E9`,
Barlow Condensed headlines, Azeret Mono labels).

## Deck structure

| Slides | Content |
|---|---|
| 1 | Title (template cover art) |
| 2 | Agenda over both parts |
| 3–16 | **Part 1 — Cell behaviors and models**: terminology & SOC, OCV (SOC/temperature/hysteresis), impedance & I·R drop, time-dependent response, equivalent-circuit models (R-int / Thevenin / Randles), aging & SOH (Keil 2016 data, Nissan Leaf case study, Xia 2021) |
| 17–30 | **Part 2 — Reliability & accelerated lifetime testing**: design lifetime, weakest component, Arrhenius equation, acceleration factor, AEC-Q100 worked example, Ea caveats, mission profiles (car / toy / solar-backup BMS), T_app sensitivity, reliability test flow, design-for-reliability |
| 31 | Key takeaways (both parts) |
| 32 | Sources & further learning (course page, 3 YouTube lectures, cited studies) |
| 33 | Thank you / Q&A |

## Rebuilding (only if you want to regenerate)

```bash
python3 -m venv .venv && .venv/bin/pip install pymupdf python-pptx matplotlib pillow
cd presentation
.venv/bin/python make_figures.py          # brand-styled figures -> assets/*.png
.venv/bin/python build_presentation.py    # builds ../BMS-Course-Presentation-AVESTA.pptx
```

Optional QA renderer (approximate preview without PowerPoint):
`.venv/bin/python pptx_preview.py` → renders every slide to `/tmp/preview/`.

- `content.py` — all slide text/structure (edit content here)
- `build_presentation.py` — clones the template's title slide and content-slide chrome
  (logo, orange rules, tag box, footer, slide-number field) and lays out the content
- `make_figures.py` — schematic figures in AVESTA colors
- `assets/` — generated figures + cropped AVESTA logo from the template

## Notes

- Brand fonts used by the template (Barlow Condensed, Aptos, Azeret Mono, HK Grotesk,
  Public Sans) must be installed on the machine presenting the deck — same requirement
  as the original template.
- Course material © Ania Mitros, PhD — compiled here for internal educational use.
