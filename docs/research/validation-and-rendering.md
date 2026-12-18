# Valid files and accurate pictures

Researched 18 December 2026. This covers two problems: files that Office has to repair, and pictures that do not match what PowerPoint shows.

## Why files break

A file can be well-formed XML and still make Office offer to repair it. The causes we found:

| Cause | Example |
| --- | --- |
| Elements in the wrong order | The format fixes the order inside a chart. Adding a title after the plot area breaks it |
| References that do not match | An axis ID that no axis has, or a chart whose embedded workbook is missing |
| Two copies of one fact | BetterOffice had a bug where renaming a table heading left the old name in a second place, and Excel repaired the file |
| Values the format allows but Office rejects | Apache POI wrote blank number formats on chart axes, "which recent versions of Excel treat as corrupted" ([change log, bug 67510](https://poi.apache.org/changes.html)) |

Charts suffer most because one chart is spread over several files inside the deck: the chart, its embedded workbook, its styles, its colours and the links between them. Libraries that edit the XML directly leave each command to keep all of these in step. Every extra command is another chance to miss one.

## Checking tools

| Tool | Licence | What it checks | Use |
| --- | --- | --- | --- |
| [Microsoft Open XML SDK](https://learn.microsoft.com/dotnet/api/documentformat.openxml.validation.openxmlvalidator) | MIT | The format's rules, some rules about meaning, the package structure, and compatibility markup ([types](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.validation.validationerrortype)). You choose the Office version | **Yes** |
| [Apache POI](https://poi.apache.org/components/index.html) | Apache 2.0 | The format's rules, through [XMLBeans `validate()`](https://xmlbeans.apache.org/docs/5.0.0/org/apache/xmlbeans/XmlObject.html) | Not as a checker, because it applies the same schema. **Yes for its test files** |
| [ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/), the official standard | Free to download | The order and type of every element | **Yes, as the source of our writer's rules** |
| officeotron | Not checked | LibreOffice's own tests can run it on the files they export ([build option](https://github.com/LibreOffice/core/blob/master/configure.ac)) | No, for the same reason |
| Real Excel, PowerPoint and Word | Installed on this Mac | Whether Office accepts the file | **Yes. This is the final judge** |

**Passing a validator is necessary but not enough.** There is a [report on Microsoft's forum](https://learn.microsoft.com/en-us/answers/questions/1288545/i-get-powerpoint-found-a-problem-with-but-the-file) of a deck with no validation errors that PowerPoint still wanted to repair. So we also open files in real Office.

## What the official sources contain

Downloaded 18 December 2026 into `reference/`: ECMA-376 fifth edition, Microsoft's SDK at commit 431ab05, and Apache POI at 3069f50.

| Source | What we use |
| --- | --- |
| ECMA-376 | Schemas for every element, including 136 types for charts. Exact drawing instructions for 187 preset shapes |
| Microsoft's SDK | 948 extra rules beyond the schema, as data we can read. 713 test files |
| Apache POI | 677 Office files, including function tests made in Excel. It calculates at least 216 of our 235 functions, so it can give a second opinion |

**The schema is not enough, and it is sometimes too strict.** We tested both sides, and the test can be repeated in [experiments/chart-rules](../../experiments/chart-rules/README.md):

- Excel saved 43 charts in your models. The official schema rejects 36 of them, because Excel writes one element after the place the schema gives it. A strict check would refuse real Excel files.
- We broke one chart in seven ways. The schema caught one, an element in the wrong place. A second, a missing closing tag, was no longer XML, so any reader would refuse it. The schema missed two series with the same number, a missing axis, a blank number format, a wrong point count and a series with no values.
- Of Microsoft's 948 extra rules, 26 are about charts. None covers those five. We read the rules but have not run the validator yet.

So our own check has to cover references and repeated facts, and it must follow what Office writes, not only what the standard says.

The plan for using these is in [implementation-plan.md](../implementation-plan.md#6-decks-and-charts).

## LibreOffice as a renderer

LibreOffice draws Office files well, and it is the usual choice for making PDFs on a server. It is not the best published result.

BetterOffice publishes a comparison of itself and LibreOffice against real Office, on 5,729 files. These are its own figures, and we have not repeated them.

| Measure | BetterOffice | LibreOffice 26.2 |
| --- | --- | --- |
| Slides: picture similarity, where 1 is identical | 0.9202 | 0.8958 |
| Spreadsheets: picture similarity | 0.8023, on 3,266 files | 0.6926, on 3,020 files |
| Documents: picture similarity | 0.8239 | 0.7762 |
| Documents: same number of pages as Word | 1,537 of 1,776 | 1,353 of 1,776 |
| Spreadsheets: recalculated results that match | 99.96% | 96.71% |
| Average time to draw a deck | 0.2 seconds | 1.7 seconds |

Source: `README.md` in the BetterOffice repository at commit a64d734. The scores came from its commit bc445066.

Two conclusions:

- A purpose-built engine can beat LibreOffice, so this is a realistic bar for ours.
- Neither matches Office exactly. Both must be judged against real Office, never against each other.

**On this Mac,** LibreOffice 25.2 takes up 785 MB. It took 6 seconds to turn the smallest test model into a 28-page PDF, including starting up.

### Our choice

| Job | Use LibreOffice? | Why |
| --- | --- | --- |
| The editor | No | People edit on the page, in the browser. LibreOffice would have to run on a server and send pictures |
| PDFs and the pictures agents check | Not by default | They must match the editor. With two renderers, the agent could fix something the person never sees |
| **The score to beat** | **Yes** | We score our pictures and LibreOffice's against the same Office PDFs |
| A safety net | If needed | If our decks score below LibreOffice after unit 2.1, hosted PDFs use LibreOffice in a separate container until ours pass |

LibreOffice is under the [Mozilla Public License 2.0](https://www.libreoffice.org/about-us/licenses/). Running it as a separate program is simple. We do not copy its code, because changed files would have to be published.

### Pictures an agent can trust

If the picture is wrong, an agent "fixes" something that was right, and the deck breaks in PowerPoint. Three rules prevent this:

1. Our engine reports anything it could not draw exactly, and names the shape.
2. Agents get facts with the picture: text that overflows, shapes that overlap or leave the slide, and the size of each.
3. Agents edit shapes by ID and property, never by position in a picture.

## What we have not tested

- Which of the seven broken charts Office repairs, and which it quietly accepts. Unit 0.4 finds out.
- Our own renderer does not exist yet, and we have no test decks, so we cannot yet say how close it will be.
- Office for Windows and for Mac may differ in what they repair. This Mac can only test one.
