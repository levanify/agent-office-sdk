# Deck output: PDF, printed pages and pictures

## SL-63 · Jumps between slides in a PDF

A person who sends out a deck expects its agenda to work. A click or a word that goes to another slide in the presentation goes to the page of that slide in the PDF. This applies to words, to whole objects and to objects in a group, and to a jump forwards or backwards. Web links keep working and unsafe addresses stay out.

The page of a slide depends on what was asked for. With chosen numbers, a chosen order or hidden slides left out, a jump follows its slide to the page where it is now. When its slide is not in the file, the words stay and nothing can be clicked. A jump never leads to the wrong page. Notes pages lead to the first notes page of the slide. A handout shows several slides on one sheet of paper and has no jumps. The PDF of one slide has none either.

No request, reply, edit or saved deck changes. A PDF of a deck without jumps has the same content as before. Read the destinations from the saved file itself and not from the drawing instructions. PowerPoint and other PDF readers stay open as separate checks.

A picture that the deck shows is in the PDF too. That holds for every sound PNG: one stored in steps, as many web pictures are, and one with several clear colours. Such a file cannot go into a PDF byte for byte, so its pixels are written again.

## SL-61 · Notes pages that look like the notes

A presenter who marked a word in bold or wrote a list in PowerPoint reads the same on paper. A notes page prints the words of the notes with their look: bold, italic, colour, size, lists, indents and links. What the notes leave open comes from the notes master and its theme, as in PowerPoint. Notes that say nothing about their look use the text of that master. Long notes still run on to further pages, and no line is lost or printed twice. A notes page has the background of the notes master, so light words stay readable.

A handout shows two, three, four, six or nine slides on a sheet, the sheets that PowerPoint offers too. Four, six and nine fill rows from left to right. Three stand below each other on the left, each beside empty lines to write on, because that is the sheet that people hand out to take notes. A place without a slide has no lines. The handout master takes the same numbers, and a deck keeps its choice when it is saved, undone or opened again. The number of the slide stays under each slide.

Slides, the choice of slides, hidden slides and the rule that only an editor gets notes stay as they are. Reading the notes as text gives the same words as before.

## SL-62 · The masters that a deck brought along

A deck from PowerPoint often has a header or a footer on its notes master and its handout master. Print them. A notes page that has a header, a footer or a fixed date of its own shows that one, because PowerPoint keeps them on each page. A date that PowerPoint fills in by itself is left out, because the engine has no clock.

Setting a header or footer changes the field that the master already has and keeps its place and its look. It never adds a second one beside it. Clearing it empties the field of PowerPoint and removes one that we made. Reading the master, undo, saving and reopening agree with what is printed. Notes and handouts stay independent. A viewer still gets neither the notes master nor its words.

Check with masters written the way PowerPoint writes them, and with public decks that have a header. PowerPoint itself stays open as a separate check.

## Descriptions and reading order (SL-66)

A person who cannot see a slide hears its objects one after another. The order in which they are painted is the wrong one as soon as a background is drawn first and a title last.

- `arrangeShapes` takes `read`. `listed` puts the named objects first, in the order they are named, and leaves the others behind them as they were. `painted` takes the named objects out of that list again. Neither moves an object in front of or behind another.
- Objects in a group are ordered within their group, and a group is read where it stands.
- The order is kept in the slide itself, so undo, versions, a copied slide and a PPTX file keep it. An object that was deleted leaves the others in order. PowerPoint has no such order apart from painting, so it neither shows nor uses this one.
- Reading the content of a slide lists its objects in this order. So do the Tab key on the slide and the list "On this slide" that a screen reader finds in the editor.
- Reading one object gives its description beside its content. The list for a screen reader says the description of a table, a chart or a group before its words.
