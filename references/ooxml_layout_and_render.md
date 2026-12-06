# OOXML, Layout, Font, and Render Reference

Technical invariants enforced by `scripts/2_build_render.py` and `scripts/p2s_lib/{opc_validate,ooxml_core,ooxml_edit,render_audit}.py`.

## 1. Projection Font Floors and Spacing (16:9 `13.333 x 7.5 in`)

| Element | Target Size (`pt`) | Floor (`pt`) | Notes |
| --- | --- | --- | --- |
| Cover title (`L1`) | `28 - 32` | `24` | Bold, high contrast |
| Assertion slide title | `20 - 24` | `18` | Alert `< 16pt`; max 2 lines |
| Body bullets | `14 - 16` | `13` | Strong alert `< 11pt`; line spacing `1.20x` Latin / `1.35x` CJK |
| Table cells | `12 - 13` | `11.5` | Alert `< 10pt`; `<= 6 cols x <= 7 data rows` |
| Bottom synthesis strip | `12 - 13` | `11.5` | `~0.38-0.45 in` height |
| Source footnote | `9.5 - 10` | `9.0` | Italic muted tone near bottom margin |
| Text inside cropped figure | `>= 8.0` | `7.0` | Effective rendered pt (`min_pdf_font_pt * scale`); use `--crop-override` to zoom |

Target whitespace ratio is **`30% - 40%`** (`< 25%` emits `T2-04`). Outer margins are `>= 4%` of slide width; inter-column gap is `>= 0.14 in` (`>= 0.25 in` recommended when unboxed).

## 2. Placeholder Inheritance Pitfalls

- **Never assign `shape.text = ...` or `paragraph.text = ...`** when updating styled placeholders or starting-deck shapes; clear/update `<a:r>` elements to retain `<a:pPr>` and theme inheritance.
- **Always write all four `<a:xfrm>` attributes together** (`left`, `top`, `width`, `height`) when overriding an inherited placeholder's position in `python-pptx`; writing only `top`/`height` materializes `<a:xfrm>` with `x="0" cx="0"` (collapsing width to zero!).
- **Sparse placeholder indexing**: Index placeholders by actual `<p:ph idx="..."/>` and `@type` rather than dense list position.
- **Speaker notes guard**: Always check `slide.has_notes_slide` during read-only inspection (accessing `.notes_slide` implicitly creates an empty `notesSlide` XML part). Before writing, verify `slide.notes_slide.notes_text_frame is not None`.

## 3. Eight Canonical ECMA-376 Child-Element Order Tuples

Any raw `lxml` insertion must go through `insert_ordered(parent, child, key)` matching these strict DrawingML / PresentationML sequences (verified by `OPC-10`):

1. **`a:tcPr`**: `lnL, lnR, lnT, lnB, lnTlToBr, lnBlToTr, cell3D, [noFill|solidFill|gradFill|blipFill|pattFill|grpFill], headers, extLst`
   *(Borders `lnT`/`lnB`/`lnL`/`lnR` MUST appear strictly before `solidFill`! Three-line academic table: outer top/bottom `19050 EMU = 1.5pt`, header bottom `9525 EMU = 0.75pt`, no vertical borders, strip `firstRow`/`horzBanding` and `<a:tableStyleId>` to avoid default blue/gray shading.)*
2. **`p:txBody` / `a:txBody`**: `bodyPr, lstStyle, p`
3. **`a:p`**: `pPr, [r | br | fld | AlternateContent | m], endParaRPr`
4. **`a:rPr` / `a:defRPr` / `a:endParaRPr`**: `ln, [fill], [effectLst|effectDag], highlight, [uLnTx|uLn], [uFillTx|uFill], latin, ea, cs, sym, hlinkClick, hlinkMouseOver, rtl, extLst`
   *(`<a:latin>`, `<a:ea>`, `<a:cs>` MUST appear strictly before `<a:hlinkClick>`!)*
5. **`a:pPr`**: `lnSpc, spcBef, spcAft, [buClrTx|buClr], [buSzTx|buSzPct|buSzPts], [buFontTx|buFont], [buNone|buAutoNum|buChar|buBlip], tabLst, defRPr, extLst`
6. **`a:tblPr`**: `[fill], [effect], [tableStyle|tableStyleId], extLst`
7. **`p:spPr` / `a:spPr`**: `xfrm, [custGeom|prstGeom], [fill], ln, [effect], scene3d, sp3d, extLst`
8. **`p:presentation`**: `sldMasterIdLst, notesMasterIdLst, handoutMasterIdLst, sldIdLst, sldSz, notesSz, smartTags, embeddedFontLst, custShowLst, photoAlbum, custDataLst, kinsoku, defaultTextStyle, modifyVerifier, extLst`

## 4. CJK `<a:ea>` XML and Theme Font Resolution

When a run contains CJK text, write explicit `<a:ea>` (in addition to `<a:latin>`) and set `lang="zh-CN"`:

```xml
<a:rPr lang="zh-CN" dirty="0" sz="1400">
  <a:latin typeface="Calibri"/>
  <a:ea typeface="Noto Sans CJK SC"/>
</a:rPr>
```

If `<a:theme>` defines an empty `<a:ea typeface=""/>` inside `<a:majorFont>` or `<a:minorFont>`, resolve from `<a:font script="Hans">` -> `Hant` -> `Jpan`.

## 5. Metric-Compatible Linux Font Map (`fc-match` Dual Probe)

Each declared font is probed via `fc-match --format="%{family}\t%{style}\t%{file}\t%{index}\n"` for both `:lang=en` and `:lang=zh-cn` (retaining `.ttc` collection `%{index}` for `PIL.ImageFont.truetype(..., index=idx)`):

| Proprietary Font | Metric-Compatible / Open Fallback |
| --- | --- |
| `Calibri` | `Carlito` |
| `Cambria` | `Caladea` |
| `Arial` | `Liberation Sans`, `Arimo` |
| `Times New Roman` | `Liberation Serif`, `Tinos` |
| `Courier New` | `Liberation Mono`, `Cousine` |
| `Consolas` | `DejaVu Sans Mono`, `Liberation Mono` |
| `Microsoft YaHei` / `SimHei` / `PingFang SC` | `Noto Sans CJK SC`, `Source Han Sans SC`, `WenQuanYi Zen Hei` |
| `SimSun` / `Songti SC` | `Noto Serif CJK SC`, `AR PL UMing CN` |

## 6. Unicode Bullets (Ban on Wingdings / Symbol)

Always emit `<a:buSzPct val="100000"/>`, `<a:buFontTx/>`, and `<a:buChar char="\u2022"/>` (Unicode bullet). Avoid `Wingdings`, `Wingdings 2/3`, `Webdings`, `Symbol`, `Marlett`, and `Zapf Dingbats`, which map to broken glyphs on headless Linux LibreOffice (`T2-03`).

## 7. Media Hygiene, Multi-Figure Grids, and Equations

- **`fit_contain`**: Apply `PIL.ImageOps.exif_transpose` (handles JPEG EXIF Orientation 6/8) and normalize anisotropic DPI (`dpi_x != dpi_y`) to square `300x300` PNG; pass **only** `width` (when width-bound) or **only** `height` (when height-bound) to `slide.shapes.add_picture` (`ar_drift < 0.01`). When an image is already unrotated, isotropic, and opaque (or on a light theme), embed its **exact original bytes** so `ppt/media/*` SHA-256 matches Stage 1 `crop_sha256` verbatim.
- **Dark-theme backing card**: When slide-master background luminance `L < 0.35`, transparent (`RGBA`/`LA`) or white-corner (`L > 0.85`) scientific figures receive an opaque `#FFFFFF` backing card (`0.06 in` padding) and alpha compositing onto white.
- **Multi-figure grid (`L3`)**: Use `2`-panel side-by-side or `2x2` grid with aligned micro-headers and consistent gutters.
- **Display equations (`L6`)**: Inline formulas stay native editable Unicode + sub/superscript runs. Multi-line display equations (`<= 6/deck`, `15s/eq`) render via `xelatex` (`standalone`, 300 DPI) -> `matplotlib.mathtext` (300 DPI) -> Unicode text fallback, preserving source LaTeX in `cNvPr/@descr` (`alt_text`).

## 8. Dual-Store Charts, SmartArt, and Transactional `delete_slides`

- **Charts**: **Never call `Chart.replace_data()`** in Edit mode (it strips `<c:errBars>`, `<c:dPt>`, `<c:dLbls>`, and combo plots). Update equal-length literal 1D ranges synchronously inside embedded `.xlsx` (`openpyxl`), `<c:numCache>`, and `<c:strCache>`, replacing `chart_part._element` via `pptx.oxml.parse_xml` so `XmlPart` serializes the updated XML (`|diff| <= 1e-9`). Always force `value_axis.minimum_scale = 0.0` on non-negative bar/column charts in Create mode.
- **SmartArt**: Inspect both `ppt/diagrams/data*.xml` and rendered `ppt/diagrams/drawing*.xml`; flag divergence as `T2-09`.
- **Transactional `delete_slides`**: Remove slide references cleanly in 5 steps: (1) `p14:sectionLst` (drop empty `section`/`ext`), (2) `p:custShowLst`, (3) cross-slide `ppaction://hlinksldjump` + drop rels, (4) deleted slide's `notesSlide` bidirectional rels and `comments` rels, (5) `<p:sldId>` + presentation rel.
- **Deterministic ZIP repacking**: Reorder raw ZIP member bytes without re-serializing XML via `xml.etree` (which injects `ns0:` prefixes and strips `mc:Ignorable` declarations). Fix `date_time=(2020,1,1,0,0,0)`, mode `0644`, `ZIP_STORED` for media, `ZIP_DEFLATED(6)` for XML, and normalize inner `ppt/embeddings/*.xlsx` timestamps.

## 9. Minimal Beamer `.tex` Fallback

Only generate a `.tex` / Beamer deck if `task.md` explicitly mandates LaTeX Beamer output (default deliverable is always `.pptx`). Keep fallback frames minimal (`\documentclass[aspectratio=169]{beamer}`, `\usetheme{default}`, `xeCJK` only when CJK characters are present, 1 figure + 3 concise bullets per frame, compile with `xelatex -interaction=nonstopmode -halt-on-error`).
