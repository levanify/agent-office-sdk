# SH-03 · Autofit and manual sizing

Measure column content using the advances of the fonts shipped with the renderer. Preserve the displayed number format, rich text, explicit wrapped lines, indentation, stacked letters and projected size of rotated labels. Exclude hidden rows and titles spanning multiple columns. Do not change visibility when fitting. Respect the spreadsheet limits on column width and row height. A row in automatic mode must reflow when text or width changes and recover after undo. Retain manual sizes and fitted column widths when reopening.

Use the actual loaded faces as an independent check of stored column widths in XLSX. Exercise explicit and fitted sizes through the editor and the registered setSize command, undo and redo, atomic refusal, retry, access and revision checks. Keep all dimension decisions deterministic on replay, including on servers without a drawing surface. Record any limitations for fonts, shaping and native Office separately.
