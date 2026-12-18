# draw

Everything that is drawn the same way in each file type.

- `fonts/` and `text/` measure, shape and break text with our own copies of the fonts
- `charts/` is the one model of a chart, its one writer and its one painter
- `paint/` puts drawing instructions on a canvas
- `locale/` is number formats and sorting that do not depend on the computer
- `edits/` has the edits that several types share: comments, links, sources, charts
- `editor/` has the controls and the look that every editor uses

A page is drawn from instructions (`model/drawing.ts`), so the screen, the PDF and the picture agree.
