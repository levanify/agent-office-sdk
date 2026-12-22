# SH-58 Box and whisker snapshots

Sheets addChart accepts snapshotBox with a median rule of include or exclude, kind scatter and one local sample in data.series. The chart editor offers the same choice for one row or column. The input can contain numbers, blanks and text. Count only numbers and refuse an empty numeric sample. Refuse conflicting bin, Pareto or bridge settings, multiple series, two-dimensional references and remote sources. Only Sheets advertises this option.

Use the existing distribution calculation. Split an odd sample at the middle, including the middle number in both halves only when requested. For an even sample the halves are the same under either rule. The box spans the two quartiles and its inner line marks the median. Whiskers extend to the most extreme sample values within 1.5 times the interquartile range. Keep every observation outside those limits as a separate point.

The resulting file contains editable straight scatter lines and isolated markers with numeric values. It is a snapshot. Later changes to the sample do not change the plot. The editor must say this before insertion. This is not an Excel extended box chart object. Inspect exported X and Y values, point styles, visible rendering, undo, redo and reopening for both rules. Existing histogram and Pareto snapshots retain their original semantics.
