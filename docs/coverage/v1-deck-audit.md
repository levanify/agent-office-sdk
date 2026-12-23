# Decks for version 1: what the ten unrecorded features already do

Read at `ad7b0a40f` on 23 December 2026, before any change of this pass. None of the ten rows had a claim, a linked test or a receipt. All ten have code. The questions are what that code does for a person, what is missing, and what already proves it.

## How it was checked

The code of each path was read. The existing suites ran on this revision: 137 tests in ten files of the deck, returned-file and picture packages, and 20 tests of `packages/checks/src/server/decks.test.ts` against the local database. All passed.

Those tests use decks that they make themselves. So 184 presentation files from the Apache POI and BetterOffice test sets were opened too. They are on this machine only, under `reference/`, and are never committed. 168 opened and 16 were refused.

| Question on public decks | Result |
| --- | --- |
| Change a text on every slide with notes, a transition or an animation, save, reopen | 451 slides changed. 89 notes, 249 transitions and 434 animation trees came back. The only differences were where a namespace is declared and `<x></x>` written as `<x/>` |
| Delete one animated object, save, undo | 61 slides. No timing pointed at a missing object, the others kept their order, no new fault, and undo gave the slide back |
| Export to PDF | 167 of 167 had one page size, equal to the slide |
| Jumps from one slide to another in those PDFs | 115 jumps in the decks, none in the PDFs |
| Header, footer, date and page number of the notes master | 36 of 40 masters have them. Printed notes ignore them |

## Each feature

| ID | Works now | Missing | Proved by |
| --- | --- | --- | --- |
| SL-55 PowerPoint import | PPTX, PPTM, POTX, POTM, PPSX, PPSM. Unknown parts stay. Damaged, foreign and add-in files are refused in words | The older binary PPT. It is refused with advice to save it again | `F01 opens and saves each kind of file`, `F04 refuses damaged files`, `F05 keeps parts and content that we do not know` |
| SL-56 PPTX generation | Slides, notes, native charts with their workbook, tables, diagrams as grouped shapes. Full and clean copies | A case that reads the file with another program. PowerPoint itself | `F01 gives back each byte`, `F02 changes one text`, `D11 saves the notes and the chart`, `P08 gives a clean copy` |
| SL-57 Notes fidelity | Bold, lists and links in notes survive a change of the words. Viewers get none | A case on files of other programs, and one that follows the notes master | `D11 keeps bold words, lists and links`, `D11 changes a part of the notes`, `P11 sends a viewer no notes` |
| SL-58 Transition fidelity | Kept with their timing when the slide changes. Fade, push and wipe can be set | A case that changes a title, and one on effects that we do not offer | `D11 forgets the animation of a deleted shape` looks at one fade |
| SL-59 Animation fidelity | Kept. Deleting an object takes only its own steps, and undo returns them | A case with a trigger, a group and several steps | `D11 forgets the animation of a deleted shape` |
| SL-61 Print layouts | Slides, handouts with 2, 4 or 6, notes pages that run on, hidden slides on request, a chosen order | Notes print as plain words. Three and nine to a page | `R01 prints visible slides, compact handouts and private speaker pages` |
| SL-62 Notes and handout masters | Header, footer and grid can be set, read, printed, saved and undone | The fields of a master that PowerPoint made are not printed, and setting a header adds a second one beside it | `R01 edits and reads independent print masters` |
| SL-63 Direct PDF | Made without a browser. Words stay words, fonts are embedded, web links work, hidden slides follow the request | A jump to another slide does nothing | `T14 keeps the words as words`, `T14 carries its own fonts`, `T14 follows safe links` |
| SL-64 Still images | One slide or up to 32 in a ZIP, PNG or JPEG, 64 to 7,680 pixels wide, a chosen background | A case that names this feature | `R01 exports slide images of a chosen width`, `R01 downloads a batch in slide order` |
| SL-66 Alt text and reading sequence | Every kind of object takes a description, tables, charts, groups and lines too, and PPTX keeps it | Nothing reads the description of a table, chart or group back. No order for reading apart from the order of painting. The PDF has no descriptions | `D08` edit cases for `setShapeStyle` |

## Order of the work

1. Jumps between slides in the PDF. An agenda slide that does nothing in the file that is sent out is the loss a reader notices first.
2. Notes pages and handouts that look like the deck's own masters, with the look of the notes.
3. Descriptions and a reading order.
4. Cases for what works already: SL-56 to SL-59 and SL-64.
5. Binary PPT, which is the largest and which fewest people need.

## What needs somebody else

PowerPoint itself has to open the results: playback of transitions and animations, printed pages beside its own, and a file it saved again. SL-49 to SL-52, the presenter, belong to another worker and are not part of this.

## After this pass

The table above is the state before the work. This is the state after it. Every row stays partial, because PowerPoint itself has not opened any of these files.

| ID | What a person gets now | Still missing |
| --- | --- | --- |
| SL-55 PowerPoint import | PPT files of PowerPoint 97 to 2003 open as decks: slides, words with their look, shapes, groups, pictures, masters, notes, web links, hidden slides. The notes of the import say what was left out. Of 147 public PPT files, 113 open and 34 are refused with a reason. A file made to break the reader is refused or opened within seconds | Animations, transitions, sounds, comments, macros and embedded objects of a PPT file. Macintosh pictures. PowerPoint 95. A PPT file with a password. Writing PPT |
| SL-56 PPTX generation | As before, now with a case that opens the file again and edits its diagram, notes and chart | PowerPoint itself |
| SL-57 Notes fidelity | As before. Notes of public decks survive an edit of their slide | A file that PowerPoint saved again |
| SL-58 Transition fidelity | As before. Every transition of the public decks survives an edit of its slide | Playback in PowerPoint |
| SL-59 Animation fidelity | As before. Deleting one object of a public deck takes only its own steps, and undo returns them | Playback in PowerPoint |
| SL-61 Print layouts | Notes pages print the look of the notes and the background of their master. Handouts take two, three, four, six or nine slides, three of them beside lines to write on | Nothing known |
| SL-62 Notes and handout masters | Header, footer, date and page number of an imported master are printed, and an edit changes the one that is there | A date that follows the day is printed as it was saved |
| SL-63 Direct PDF | Words and objects that go to another slide do so in the PDF. Interlaced PNG pictures and those with several clear colours are no longer lost | Descriptions and structure for screen readers |
| SL-64 Still images | As before, now with cases of its own | Nothing known |
| SL-66 Alt text and reading sequence | An order for reading apart from the order of painting, for people, HTTP and MCP. The description of every kind of object can be read back | PowerPoint has no place for a separate order, so it reads the order of painting. Presenting tells a screen reader nothing |

The PNG loss was in the painter that all PDF files share, so documents and spreadsheets gain from the repair too.

Two repairs reach further than decks. An Office file with thousands of parts opens faster, because the type of a part is no longer searched for in the whole list. Reading a slide with thousands of shapes no longer grows with the square of their number.
