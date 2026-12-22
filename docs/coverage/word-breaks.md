# DO-26 · Discretionary word breaks

D01 and W05 apply to a reader, author or agent opening, editing and exporting a Word paragraph. Preserve the difference between a hard hyphen, an authored soft hyphen and an automatic line break.

## Authored break

An author can type U+00AD via the normal text edit operations or import a Word softHyphen element. Treat it as one source character for positions, editing and persistence. It has no ink or advance in a word that fits. When a line must wrap there, draw one hyphen at the end of that line using the preceding text size and font, and include its measured advance in fitting, alignment and caret placement. Never replace the actual source with a hard hyphen. A trailing mark, one before whitespace, or one without preceding letters does not create an extra visible mark or a new empty line. Emergency wrapping for an overlong word must continue to make progress even when the hyphen would not fit.

Use the same line metrics for editor, print and exported pages. Check exact visible text on both sides of a measured width boundary, the measured width against a hard hyphen, source positions, and preservation across serialization and reopening. Check that unrelated paragraph layout regressions still pass. Candidate discovery must require no additional service, language package or external data. It must preserve existing read and write permissions, tenant boundaries, undo, retry, and conflict handling. No history is written on reflow. Avoid extra font work on ordinary paragraphs without breaks.
