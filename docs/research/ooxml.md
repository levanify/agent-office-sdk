# OOXML: how the SDK should handle it

Checked 18 December 2026. "Source" means we read the code at the linked commit; we ran no library and opened no file in Office. "Inference" is our reasoning. "Unverified" means no primary source confirmed it.

Faults we found in our own drawing, one by one, are in [ooxml-quirks.md](ooxml-quirks.md).

## Answer

Keep the original OOXML package as the source of truth. Let people and agents change it through typed operations that rewrite only the parts they touch, and keep every other part byte for byte. Write finance charts as classic `c:` charts by default. Read and preserve `cx:` charts, but do not depend on them.

Prototype this on an existing Apache-2.0 engine before writing our own. Two appeared in July 2026 and already work this way.

## 1. What the standard covers

- ECMA-376 has four parts: markup reference, packaging (OPC), markup compatibility, and transitional features ([Ecma](https://ecma-international.org/publications-and-standards/standards/ecma-376/)). Strict is a subset of Transitional without legacy features ([Microsoft](https://learn.microsoft.com/office/open-xml/about-the-open-xml-sdk)). Read both, write Transitional (our recommendation).
- WordprocessingML, SpreadsheetML and PresentationML describe the three file types. DrawingML covers shapes, themes and the classic `c:` chart part, which all three share.
- Newer charts (`cx:`, "chartex") are a separate Microsoft part with its own content type ([MS-ODRAWXML 2.1.5](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/5d0d453e-adac-43be-a797-59b9916593dd)). The schema allows eight layouts: boxWhisker, clusteredColumn, funnel, paretoLine, regionMap, sunburst, treemap, waterfall ([schema data](https://github.com/dotnet/Open-XML-SDK/blob/main/data/schemas/schemas_microsoft_com_office_drawing_2014_chartex.json)).
- Microsoft extensions are in [MS-ODRAWXML] (drawing, charts) and [MS-XLSX] (spreadsheets). [MS-OI29500](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/1fd4a662-8623-49c0-82f0-18fa91b413b8) records how Office implements the standard.

**What the files do not tell you.** They store inputs and some cached results, not the layout algorithm:

- Autofit stores a `fontScale`, not how to compute it ([normAutofit](https://learn.microsoft.com/dotnet/api/documentformat.openxml.drawing.normalautofit?view=openxml-3.0.1)).
- Excel column width depends on the rendered digit width of the default font ([column](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.column?view=openxml-3.0.1)), so a missing font moves everything.
- Chart auto-layout is unspecified. One open source renderer had to pin its constants to PowerPoint's output ([source](https://github.com/yukiyokotani/office-open-xml-viewer/blob/13613592373cfa448dbd3d0f07c158772221a842/packages/core/src/chart/layout.ts#L462-L470)).
- Theme and style inheritance is specified, but spread over theme, master, layout, placeholder and shape, so partial implementations get colours and fonts wrong (inference).

Implementing the whole schema would therefore still not make output match Office.

## 2. Where common tools fall short

| Tool | Cannot write | Loses on round trip | Renders |
|---|---|---|---|
| python-pptx 1.0 | Multi-plot (combo) charts ([docs](https://github.com/scanny/python-pptx/blob/278b47b1dedd5b46ee84c286e77cdfb0bf4594be/docs/user/charts.rst)); waterfall and other `cx:` charts ([#583](https://github.com/scanny/python-pptx/issues/583)) | Keeps XML it does not model, but `replace_data` swaps the whole embedded workbook for a generated one ([source](https://github.com/scanny/python-pptx/blob/278b47b1dedd5b46ee84c286e77cdfb0bf4594be/src/pptx/chart/chart.py)) | No renderer |
| python-docx | Charts ([#179](https://github.com/python-openxml/python-docx/issues/179)) | Unmodelled parts appear to survive (inference) | No renderer |
| openpyxl 3.1.5 | `cx:` charts (source). It does support [secondary axes](https://openpyxl.readthedocs.io/en/stable/charts/secondary.html) | Shapes, by its own [warning](https://openpyxl.readthedocs.io/en/stable/tutorial.html). Its extension class keeps only a `uri`, so labels-from-cells are dropped (source) | No renderer |
| PptxGenJS 4.0.1 | Waterfall ([#493](https://github.com/gitbrent/PptxGenJS/issues/493)). It does write combos with secondary axes ([source](https://github.com/gitbrent/PptxGenJS/blob/3c9ec1b687c174952166f6a34b5e87ebf69fa469/src/gen-charts.ts#L613)) | Cannot open a file ([#1450](https://github.com/gitbrent/PptxGenJS/issues/1450)) | No renderer |
| docx (npm) 9.17 | `cx:` charts (none listed). Native charts, including combos, are now [supported](https://github.com/dolanmiu/docx/blob/7185c0bbdd76c1e58d125733a635013ae0766dfc/docs/usage/charts.md) | Patches templates and keeps chart styling ([docs](https://github.com/dolanmiu/docx/blob/7185c0bbdd76c1e58d125733a635013ae0766dfc/docs/usage/chart-templates.md)) | No renderer |
| ExcelJS 4.4.0 | Charts ([#141](https://github.com/exceljs/exceljs/issues/141)) | Charts vanish ([#1173](https://github.com/exceljs/exceljs/issues/1173)); its drawing reader only handles pictures (source) | No renderer |
| SheetJS Community | Charts are a [Pro feature](https://sheetjs.com/pro) | Community behaviour unverified | No renderer |
| LibreOffice 26.8 | Cannot author `cx:` charts | Used to lose `cx:` charts ([tdf#165742](https://www.libreoffice.org/bugzilla/show_bug.cgi?id=165742)); now round-trips them in part, with Pareto export [incomplete](https://github.com/LibreOffice/core/commit/2dba43e317) when added. Data label ranges [still reported lost](https://www.libreoffice.org/bugzilla/show_bug.cgi?id=152141) in XLSX | Shows an "unsupported chart type" [message](https://github.com/LibreOffice/core/commit/ef9c1d57ad) for `cx:` charts |

**Why results look basic.** Most libraries only write files, so nobody sees the result before delivery. They expose a small part of the chart schema, so callers fall back to default styling. `cx:` charts also need style and colour side parts; one implementer reports that PowerPoint flags the file as corrupt without them ([mschart](https://rdrr.io/cran/mschart/src/R/ms_chart_ex.R)). And many pipelines check their output in LibreOffice, which cannot draw `cx:` charts at all.

## 3. Finance-grade charts

think-cell's output is ordinary PowerPoint shapes and chart objects. Editing them without think-cell works, but its smart behaviour is lost ([manual](https://www.thinkcell.com/en/resources/manual/compatibility)). Its value is layout and recalculation: difference and CAGR arrows update with the data ([manual](https://www.thinkcell.com/en/resources/manual/chartdecorations)). So the quality bar is reachable with classic charts plus a good layout engine.

| Need | Classic `c:` | `cx:` |
|---|---|---|
| Waterfall / bridge | Stacked columns with an invisible base, or [up/down bars](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.charts.updownbars?view=openxml-3.0.1). Crossing zero needs extra series | Native, with subtotals, but no stacked columns ([Indezine](https://www.indezine.com/products/powerpoint/learn/chartsdiagrams/365/waterfall-charts.html)) |
| Football field | Stacked bars with an invisible first series | No matching layout |
| Combo, secondary axis | Yes | No line or stacked layout in the schema, so no (inference) |
| Labels from cells | Yes, through [`c15:datalabelsRange`](https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2013.drawing.chart.datalabelsrange?view=openxml-3.0.1) | Unverified |
| CAGR arrows | A drawing [on top of the chart](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.charts.usershapesreference?view=openxml-3.0.1), or slide shapes. The SDK must recompute them | Slide shapes only |
| Broken axis | No element for it on the [value axis](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.charts.valueaxis?view=openxml-3.0.1). Fake it with adjusted data, custom labels and a break shape | Same |
| Linked workbook | [`c:externalData`](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.charts.externaldata?view=openxml-3.0.1) | `cx:externalData` |
| Theme colours | `a:schemeClr` | `a:schemeClr` |

One chart value lives in up to three places: the embedded workbook, the chart's cache, and the label cache. A chart edit must update all three together, or the chart changes when someone clicks Edit Data.

## 4. Options

**(a) Own model plus exporter.** Easiest to edit and merge, but anything the model lacks is lost on import. Univer works this way: its Exchange layer maps files to and from its own snapshots, and import/export and Slides are outside the open source repo ([README](https://github.com/dream-num/univer)).

**(b) Package as truth, patched.** Preserves what we do not understand and lets us widen support gradually. It costs more per editing feature, and rendering is still our problem.

**(c) License an engine.**

| Engine | Formats and editing | `cx:` charts | Licence and published price |
|---|---|---|---|
| [ONLYOFFICE](https://www.onlyoffice.com/pricing) | All three, browser, co-editing | [Opens](https://github.com/ONLYOFFICE/DocumentServer/blob/master/CHANGELOG.md) histogram, waterfall, funnel (8.2) | AGPL or commercial. Enterprise from $33 per connection per year; Developer (needed for SaaS and own brand) by quote |
| [Collabora Online](https://www.collaboraoffice.com/subscriptions/) | All three, browser | LibreOffice limits (inference) | From €3.08 per user per month, up to 99 users |
| [Aspose.Slides](https://purchase.aspose.com/pricing/slides/net/) | PPTX, server library | [Lists](https://reference.aspose.com/slides/net/aspose.slides.charts/charttype/) all, including map | $999 (one developer, one location) to $19,980 (SDK) |
| [Syncfusion](https://www.syncfusion.com/sales/pricing) | Separate browser editors for DOCX, XLSX, PPTX | PPTX editor: charts are [view only](https://www.syncfusion.com/pptx-editor-sdk) | $1,199 per developer per year, each |
| [SpreadJS](https://developer.mescius.com/spreadjs/pricing) | XLSX, browser | [Draws](https://developer.mescius.com/spreadjs/docs/features/Charts/ChartTypes) waterfall, funnel, sunburst, treemap. Unsupported types become columns unless you set a [flag](https://developer.mescius.com/spreadjs/docs/features/Charts/preserve-unsupported-charts) | $999 per developer plus $12,499 per domain per year; collaboration add-on $15,499 |
| [Apryse](https://docs.apryse.com/web/spreadsheet-editor/charts) | DOCX and XLSX editing in the browser; PPTX editing unverified | Waterfall, funnel, treemap, box plot, Pareto unsupported | Not published |
| [SuperDoc](https://docs.superdoc.dev/resources/license) | DOCX, browser, agent SDK | Unverified | AGPL or commercial, by quote |
| Microsoft 365 for the web | All three, browser | Presumably full (unverified) | Only for vendors whose [business is cloud storage](https://learn.microsoft.com/en-us/microsoft-365/cloud-storage-partner-program/online/overview); each editor needs a Microsoft 365 licence |

Nutrient: we found no primary evidence of native PPTX editing (unverified).

**New open source engines**

- [BetterOffice](https://github.com/openooxml/betteroffice): Apache-2.0, Rust/WASM, published npm, Rust and Python packages. React editors for all three formats, real-time collaboration, agent tools with review. Preserves untouched parts. Its own benchmark against Office scores PPTX 0.92 SSIM to LibreOffice's 0.90. Gaps: we found no operation to add a chart and no `cx:` handling in its PPTX code, and its XLSX engine [refuses](https://github.com/openooxml/betteroffice/blob/a64d7344e308324e3fc778a6bf4ac61c382f68ed/crates/betteroffice-xlsx/README.md) row, column and sheet changes on workbooks with a `cx:` chart.
- [GenOffice](https://github.com/genspark-ai/genoffice): Apache-2.0 (except `ee/`), TypeScript desktop app. Says it rewrites only what you edit. Its PPTX engine [writes](https://github.com/genspark-ai/genoffice/blob/38b276e6e3c382d5edb445e49c11b267372e647f/packages/pptx-engine/src/chartex-build.ts) seven `cx:` types with their side parts, and reads combos and labels from cells. Its packages are private, so we would copy code rather than install it. We found no multiplayer claim in its README.
- [office-open-xml-viewer](https://github.com/yukiyokotani/office-open-xml-viewer): MIT, read only, all three formats. Claims waterfall, funnel, treemap and other `cx:` rendering.
- [Open XML SDK](https://learn.microsoft.com/office/open-xml/open-xml-sdk-design-considerations): MIT, .NET. Good for validation; provides no layout or recalculation.

All three new engines are under nine months old, and one contributor made most commits to BetterOffice. The viewer says it was written entirely by AI agents.

## 5. Recommendation

1. **Truth:** the package, versioned as a whole. Agents and editors send typed operations against stable element ids. Merge and lock on those operations, never on XML text.
2. **Engine:** spike BetterOffice for all three formats, behind a small boundary: open, read, apply, render, save.
3. **Charts:** build our own chart module, since that is the gap and the differentiator. Start with six `c:` templates: bridge, football field, combo, stacked with totals, line with CAGR, scatter. Use GenOffice and `docx` as references.
4. **`cx:` charts:** preserve always, render where we can, edit data later.
5. **Rendering:** always show the rendered result to the agent before it finishes. Ship metric-compatible fonts and warn when a font is substituted.

**Main tradeoff:** every editing feature costs more than with our own model, and we depend on young code. In return, a client's existing deck survives.

**What would change our mind**

- Users mostly create new files and rarely import: option (a) becomes cheaper.
- The spike fails the tests below: license ONLYOFFICE Developer, if the quote works and its API gives agents enough control.
- Users need exact PowerPoint rendering in the browser: only Microsoft's editor provides it, under its terms.

## Testing fidelity

Collect about 100 real, permitted decks and models, weighted to charts, and run four checks on each build:

1. **No-op:** open and save. Every part must be byte-identical.
2. **One edit:** only the expected parts may change. BetterOffice's [fidelity checks](https://github.com/openooxml/betteroffice/blob/a64d7344e308324e3fc778a6bf4ac61c382f68ed/crates/ooxml-fidelity/README.md) are a ready model.
3. **Opens cleanly:** validate with the Open XML SDK, then open in real Office and fail on any repair prompt. Validation alone does not prove Office will open it.
4. **Looks right:** compare our render with a PDF from desktop Office, per slide and per chart. Image similarity hides small label errors, so also compare chart text and positions, and have a finance reviewer score a sample. Microsoft Graph can convert to PDF but is limited to [2 MB files](https://learn.microsoft.com/en-us/graph/api/driveitem-get-content-format?view=graph-rest-1.0), and whether it matches desktop Office is unverified.

For charts, also change a value through the API, open Edit Data in PowerPoint, and confirm nothing moves.

## Addendum: BetterOffice checked in code

Read at commit `a64d734`, cloned under `reference/betteroffice`. Nothing was run.

- **Multiplayer is a CRDT** (Yrs), with a reference relay on Cloudflare Durable Objects. The relay is not a version archive.
- **Spreadsheet limits while co-editing.** Inserting or deleting rows and columns, removing, moving or renaming sheets, and editing charts beyond moving them are all refused (`apps/docs/content/docs/collaboration.mdx:169-175`). For financial models this is the most serious gap.
- **Agent edits** are batches checked against a version, applied whole or refused (`crates/betteroffice-xlsx/README.md`). This fits the plan's `apply`.
- **Charts.** Existing spreadsheet charts can be edited. I found no operation to create a chart in XLSX or PPTX.
- **Dependents** exist inside the calculation engine (`crates/xlsx-calc/src/graph.rs:605`). I found no public trace function.
- **Health on 18 December 2026:** created 11 July 2026, 425 stars, 142 open issues and pull requests. One contributor has 2,494 commits; the next has 76.
