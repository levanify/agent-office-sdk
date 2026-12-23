# Opening PPT files

SL-55. PowerPoint 97 to 2003 saved decks as binary PPT files. Opening one makes a native deck from it. The PPT file itself is not written again: the deck leaves as PPTX.

## What comes over

- Slides in their order, with their size, the first slide number, hidden slides and automatic advance times.
- Shapes, lines, text boxes, groups and pictures with their place, turn, flips, fill, outline, description and stacking. A shape whose kind has no counterpart becomes a rectangle, and the notes of the import say so.
- Text with its paragraphs, levels, alignment, spacing, bullets, fonts, sizes, bold, italic, underline, colours and links to web pages. What a text takes from its master stays right.
- The background and the drawn objects of each master, as a layout of its own, with the colours of the first master as the theme.
- Speaker notes as text.
- PNG, JPEG, BMP, TIFF, EMF and WMF pictures.

## What does not

The notes of the import name what this file lost: animations, transitions, sounds and films, embedded objects and charts, which stay as their picture, macros, comments and Macintosh pictures. A table of a PPT file is a group of boxes and lines and stays one.

## Refusals

- A file with a password is refused with that reason.
- A PowerPoint 95 file, or older, is refused with that reason.
- A damaged file is refused. Counts, sizes, depths and references are checked before anything is reserved for them, and no input makes the reader run on without end.

- A compound file that holds a locked PPTX keeps the answer it had.

## Proof

- Public files exist in both formats. The PPT and the PPTX must give the same slides, size, words, notes and number of pictures.
- Every public PPT file must open into a sound deck that saves, opens again and takes an edit, or be refused with a reason.
