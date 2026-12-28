# 🖼️ Documentation images

The files in this directory illustrate K-LCR. They do not certify a
calculation or replace the [methodology](../methodology/README.md), which
holds the regulatory sources and the requirement map.

| File | Role |
| --- | --- |
| `site.css`, `architecture.svg` | Styles and architecture illustration of the [project website](../WEBSITE.md) |
| `K-LCR_social_preview.html` | Source of the social preview image |
| `K-LCR_social_preview.png` | Social preview image, also shown at the top of the README |
| `LCR-at-a-glance-A1.pdf` | My one-page A1 poster *Liquidity coverage ratio at a glance*, state of play 27 December 2026 |
| `LCR-at-a-glance.png` | 1200 x 848 px preview of the poster, shown in the README and linked to the PDF |

<a id="social-preview"></a>

## 🪧 Social preview

`K-LCR_social_preview.html` is the source of `K-LCR_social_preview.png`, the
repository's social preview image: 1280 x 640 px and under GitHub's 1 MB
limit.

- **Layout:** a dark grid background, the `VBA { }` badge, the title
  `K-LCR`, a two-line subtitle, a status pill and, on the right, a tilted
  dashboard of the calculation. The provenance of the layout is in
  [NOTICE.md](../../NOTICE.md).
- **Status:** the pill reads "Prototype 0.2.0" and the line beside it "LCR ·
  Excel / VBA · not validated" (#187). Update them with each release, or when
  the prototype is validated or a host run is recorded.
- **Figures:** every figure is a prototype output, not a validated result:

  | Panel | Figures | Source |
  | --- | --- | --- |
  | Scope TOTAL | LCR 194.8 %; liquidity buffer 3,209.6; excess liquid assets 382.3; outflows 3,173.6; capped inflows 1,525.9; net outflow 1,647.7 (EUR millions) | `compute()` of `tools/lcr_spec.py` on the demonstration data; the capped inflows are outflows minus net outflow |
  | Inflow cap | Recognised inflows rise with inflows up to 75 % of outflows | Art. 33(1) of `SRC-02`; the curve is a sketch, not data |
  | Profile | EU selected, Basel not implemented | [PROTOTYPE.md](../PROTOTYPE.md) |
  | Smoke test | LCR of EUR, USD and TOTAL, self-test 22/22 and 46 lines, each ticked | The LibreOffice run recorded in [PROTOTYPE.md](../PROTOTYPE.md): the VBA agreed with the Python model; it is not an Excel run and the model is not an independent oracle |

- **Fonts:** Barlow, Barlow Condensed and JetBrains Mono, under the SIL Open
  Font License 1.1, loaded from Google Fonts when the page is rendered; no
  font file is stored here. Rendering therefore needs the network.

Regenerate the PNG by opening the HTML in Chromium with a 1280 x 640 viewport
at device scale factor 1. Wait for the network to be idle and for
`document.fonts.ready`, check that the three families are loaded (a family
that fails to load falls back silently), and capture the viewport. The
current PNG was rendered on 2026-11-13 with Playwright 1.63.0 and its
Chromium build on Linux; its SHA-256 is
`004a9bd8850786436336e80fe6e8061514e746c23feea6a6391c849efe9e1df6`. A
different browser or font build gives a slightly different image. Then upload
the PNG in **Settings > General > Social preview**; GitHub has no API for this
setting.

<a id="lcr-at-a-glance"></a>

## 🗺️ LCR at a glance

`LCR-at-a-glance-A1.pdf` is a one-page A1 landscape poster I made in
LibreOffice Impress (#354): the formula, the liquidity buffer and its
haircuts, the outflow and inflow rates, a worked example, the EU and Basel
differences and what changed in 2025–2026. It summarises the regulation as a
whole; it is **not** a description of what the prototype calculates, which
covers only part of it ([PROTOTYPE.md](../PROTOTYPE.md)). Its sources are
listed at its foot; it is not legal advice. The
[wiki page](https://github.com/danielep71/K-LCR/wiki/LCR-at-a-Glance) shows it
panel by panel.

| File | Size | SHA-256 |
| --- | --- | --- |
| `LCR-at-a-glance-A1.pdf` | 190,148 bytes, one page, 2384 x 1684 pt | `06d28d7e10ddb16a1470e8e9da03e3ec86ac6eb3880d41c8236b5d24edb47913` |
| `LCR-at-a-glance.png` | 514,158 bytes, 1200 x 848 px | `ee3c1bfce3463a48dc11f1ca2abe59e0320825fdc0d1b30608d2e30a8ce7ea06` |

- **State of play:** 27 December 2026. Later consultations, adoptions and
  statistics are not on it.
- **Metadata:** the PDF holds a title, the creating application and a
  creation date, and no author, organisation or file path; the PNG has no
  text chunks.
- **Fonts:** the PDF embeds subsets of Liberation Sans and Inter, both under
  the SIL Open Font License 1.1 ([NOTICE.md](../../NOTICE.md)).
- **When to replace them:** when a consultation the poster lists is
  finalised, or a rate or cap it shows changes in the texts the
  [source register](../methodology/SOURCES.md) records. Replace both files
  together, change the state of play here and in the README, and update
  their SHA-256 in `.github/binary-allowlist.json`; the wiki copy follows.
