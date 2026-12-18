# Traceability and the market

Checked 18 December 2026.

## "GitLabs" is most likely GRID

The dictated name fits GRID Labs, GRID's demo site at [labs.grid.is](https://labs.grid.is). GRID has also bought the technology of [Witan Labs](https://witanlabs.com), another spreadsheet-agent company. Witan is winding down and its tools will stop working, so nothing should depend on them.

What GRID offers:

- A headless TypeScript spreadsheet engine that runs in the browser or Node, with 500+ functions. GRID reports 99.9% agreement with Excel on its own benchmark of about 102,500 cases. [Engine](https://grid.is/engine).
- 27 agent tools, including `precedents`, `dependents`, `listErrors`, `whatIf` and `goalSeek`, also served over MCP. [Agent tools](https://docs.grid.is/agent-tools/).
- Free for evaluation and personal use only. Commercial use needs a quoted licence. [Licence](https://grid.is/license).
- Open source parts are the JSF file format types (MIT), the benchmark (Apache 2.0) and API clients. The engine is not open source.

I did not find an open source trace visualiser from GRID. The demo site needs a browser session and I only read its static files, so this still needs your confirmation.

## What Witan's research log teaches

Source: [research-log](https://github.com/witanlabs/research-log). These are the company's own measurements.

- Letting the agent write code against one API beat many small tools. They say it cut a 10 to 15 call exploration to 2 or 3 calls.
- With that approach already in place, their question-answering score rose from 74% (104 tasks) to 92% (165 tasks) in two weeks. They credit many small fixes: better search, formula tracing, documentation and engine bugs. The test set grew in between, so the two scores are not directly comparable.
- Asking the agent to define the end state before touching a cell was the best prompt change they made.
- Model-graded evaluation hid real regressions. Comparing cells, layout and pixels in code was worth the effort.

## Is there really no integrated product?

Not quite. The gap is narrower than "nobody has done it".

| Product | What it covers | What it lacks for us |
| --- | --- | --- |
| [Workiva](https://developers.workiva.com) | Documents, spreadsheets and presentations with linked numbers, plus agents and lineage | A closed enterprise application, not something a developer embeds. Reviewers call its presentation tools weaker than PowerPoint |
| [Univer Workspace](https://github.com/dream-num/univer-workspace) | Sheets, docs, slides, agent drafts, MCP | Content search, lineage, databases for sites |
| Rogo, Hebbia, Shortcut | Finance agents with citations in cells | Applications, not an SDK. Claims come from vendor pages |

What I did not find: an embeddable product that combines Office artifacts, sites with data, search that respects permissions, and lineage from a number on a slide back to its source.

Workiva sources: [July 2026 launch](https://www.businesswire.com/news/home/20260729125583/en/), [developer hub](https://developers.workiva.com), [user reviews](https://www.g2.com/products/wdesk/reviews). Linking was confirmed from third-party write-ups and reviews, not Workiva's own help pages.
