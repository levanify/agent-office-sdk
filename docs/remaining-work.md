# Remaining work after 0.1.0-beta.4

Taken from [known-gaps.md](known-gaps.md), [release-1.md](release-1.md), [release-checklist.md](release-checklist.md) and the review notes of 23 December 2026.

## First

- Let `bun run ready beta` read the reports of the full run on GitHub, so that it can say "beta: ready". For 0.1.0-beta.2 every test that GitHub can run ran there on the last commit, and the command was not used.
- Repair the test W01 in `document-fragments.test.ts`. It reloads the page after "Save fragment" before the change is surely on the server, so the fragment can be missing on a busy computer. Read the revision before the click, and wait until the server has another one before the page loads again. Do it when the first failures of DO-53 and CMD-DOCUMENT-BUILDING-BLOCK are recorded again, because they are tied to the content of this file.
- Wait in the PDF browser tests until a button is on before pressing a key on it. Playwright's `press` and `focus` do not wait for that, and the PDF controls are off until the live connection is up, so the key can get lost. `form-field.test.ts` failed that way once on GitHub and is repaired. The other `pdf-*.test.ts` files in `packages/checks/src/beside-chat` press a key directly in 24 lines. Which of them can really come too early was not looked at.
- Look into the test D11 D12 in `audio-track.test.ts`, line 140. On GitHub it once read 1757 ms where the clip ends at 1750. The cause is not known. The player pauses and goes to the exact end in one step (`packages/draw/src/editor/hooks/media-player.ts`), so the test cannot have read the time between the two. Find out whether the browser reports the end late or the player stays 7 ms behind it. The file holds the recorded first failures of SL-42, SL-44 and CMD-DECK-SET-MEDIA.
- Do not send every client story through HTTP and MCP together to save time without a new idea. It was measured on GitHub on 24 December 2026, twice before and twice after: it changed 167 test files and saved about 2 percent of the machine time, while two runs of the same code differed by 8 percent. `same-over-both-doors.test.ts` compares the two for five typical stories.
- Test two cases beside a colleague in the dialogs of Documents. Marking a subject after somebody changed the sort order of the subject index (`subject-dialog.tsx`), and renaming or removing a bookmark that somebody has removed (`bookmark-dialog.tsx`). Both should refuse and keep the text.
- Save a file with a password in less time. On a busy computer about 25 seconds were seen for one save. The key needs 100,000 digest steps (`packages/ooxml/src/protection/password-key.ts`, line 27), and each one is a separate wait for WebCrypto (`file-cipher.ts`, line 56). `encrypted-workbooks.test.ts` can then run into its limit of 60 seconds, on the beta too. Look for a way with fewer waits that gives the same bytes.
- Correct the note in a downloaded workbook for a formula that Excel cannot load. It gives the wrong reason: "it could hide the missing number".
- Correct the answer to an agent that sends somebody else's `request` with an edit. It says to leave the request out, but an edit needs one.
- CI: name the Compose project in the last step, so that it removes only its own containers.

## Found while agents worked on messy workbooks

Twelve real files on 27 December 2026. What went wrong with numbers or formulas is repaired. This is still open:

- A pivot table that ONLYOFFICE wrote stops edits that move rows, also on other sheets, and cannot be removed here.
- 3-D charts are drawn as an empty frame, and so are tick boxes. Pictures of a workbook have no Chinese, Japanese or Korean letters if the server has no font for them.
- Charts and pictures of an XLS file are left out, and merged cells, comments, links and rules of an XLSB file. The notes of the file say so.
- Conditional formats cannot be given borders.
- A new pie chart stands where it covers a heading below it.
- A numbers-only copy does not say that it leaves out comments and equations.
- Whether Excel writes French short months with a full stop (`janv.`). We write none. The workbook of questions for the next check with Excel asks it.

## Proof that is missing

- Measure speed again. 16 features are released without it.
- Compare the eleven features with Office that the owner released without it: five kinds of pivot table, three uses of passwords, macros in a workbook, macros and controls in a deck, usage rights for a deck.
- Open a locked presentation in PowerPoint, and a Word file that our server locked in Word.
- Try Office for Windows.
- Try Windows, Safari, Firefox, touch, screen readers and real internet traffic.
- Check in a PowerPoint slide show that a path starts after a click on another shape. PowerPoint's scripting on the Mac cannot read this.
- Compare the 214 functions that have no call in the comparison with Excel.
- Compare a movie with one that PowerPoint made.
- Make a list of all fields that were added since the last public version.
- Give the 14 parts that share the tests of another feature a record of their own.
- Pass the stricter check for a release to customers.
- Let the Office check open each file a second time after Office saved it. The tool does not do that. On 24 December 2026 it was done by hand for `new-kinds-newer-format` in all three apps and for 32 saved workbooks in Excel, with charts and without, and all of them open.

## Releasing

- Build and try the amd64 image.
- Sign the tag, and publish proof of where the files were built.
- Publish the packages on npm.

## Sheets

- Let pivots with a filter, slicer, date window, running total, calculated measure or chart leave as Excel pivots. The full copy refuses them today.
- Let workbooks above about 1.5 million numbers, 240,000 simple formulas or 750,000 short texts be changed.
- Calculate the rare formulas as Excel does: 5 of 179 that we tried from XLS and XLSB files, criteria without a matching heading in `DSUM` and its family, about 45 older functions with a whole range, and lists in `ISPMT`, `PDURATION` and `HYPGEOM.DIST`.
- Remove duplicates from only the chosen columns. Today it removes the whole row.
- Insert and remove rows and columns in workbooks with buttons, form controls or embedded objects.
- Show `#REF!` in a sensitivity table whose input cells were deleted. It keeps its old numbers today, marked as out of date.
- Keep closed groups after an XLSX download and upload when a row or column was inserted beside their button.
- Let people colour the new first point of a chart after they inserted a row above its data and widened its range to include that row. Today this is refused with "The point that this changes is no longer in the chart", for column and pie charts too.
- Draw sheets that run from right to left in that direction.
- Show in the editor where a full page ends, and let people set page breaks there.
- Say so when a sheet command has nothing to do.
- Shorten the message of a refused paste. It lists every cell that fails.
- Save report recipes, and run reports on a schedule.

## Documents

- Keep two more dialogs usable while a colleague works. When anybody changes anything in the document, Word fields (`word-fields-dialog.tsx`) and fragments (`fragments-dialog.tsx`) in `packages/doc/src/editor` switch off their buttons and ask you to reopen them. Use `answers-to-fields.ts` there, as the other dialogs do. The test of fragments in `document-fragments.test.ts` expects the old behaviour and holds recorded first failures, so settle that first. Found by reading the code, not tried.
- Mark typed text when Track Changes is switched on in the file.
- Make very long tables faster. With 4,000 rows, shading all cells took 7.8 seconds on an earlier build.
- Fill slots such as `{{Client}}` in text boxes in a mail merge, and name braces that `populate` cannot fill.
- Compare formatting too in a comparison of two documents, and pictures, notes, headers and footers that only the first one has.
- Leave no empty paragraph or empty named field after "reject all" in a comparison.
- Edit text boxes with mixed formatting.
- Break pages in the same places as Word, and list page numbers in a new contents table also when the screen shows no pages.
- Say in a note that a DATE or TIME field prints the date that was saved last.
- Make a clean copy of a file with a damaged chart.
- Keep tables inside the width of a narrow column.
- Put a contents table at the caret when it stands before the first letter of a paragraph.
- Keep phonetic readings in ODT copies, and more formatting and objects in ODS copies.
- Name lost words of old text boxes in the notes of an ODT copy.
- Ignore upper and lower case of link IDs in the signature check, and say more exactly when parts were not signed.
- Read the old name for the records of replies that a test version of Word 2013 used.

## Decks

- Let people and agents change a diagram again after Word or PowerPoint saved it. Until then, give the reason in the refusal, and give agents its texts.
- Draw formulas in the text of a slide.
- Name in the message about an old PPT file that tables became groups and that speaker notes lost their look.
- Open PPT files with a password, and files from PowerPoint 95.
- Name `invalid` in the published refusals of `setPosition`.
- Play clips and paths that wait for a click in a movie, and make movies outside Chrome.
- Offer buttons to type or copy words that could not be saved.

## For all three

- Keep a typed change when another change to the same paragraph was saved first and the words still fit.
- Show unsaved text in Decks and Sheets before the person leaves the text box or the cell.
- Draw a group of a treemap or sunburst twice when its rows are not next to each other, as Office does. We draw it as one group.
- Try what gets lost when a file with a funnel, treemap or sunburst is downloaded and uploaded again: from reading the code, not from a measurement, line settings of an earlier chart kind (markers and smoothing) can be missing after changing back, and an error such as `#N/A` in a funnel of a deck or document should come back as a blank.
- Bring fonts for Chinese, Japanese and Korean text.
- Check the structure of DOC, XLS, XLSB, ODT, ODS and RTF files before a download, as for the newer formats.
- Give a full copy the current title after a file was renamed.
- Give the letters of a mail merge a title of their own.
- Open the public test files that do not open yet: 33 of 496 workbooks, 23 of 718 documents and 17 of 362 decks on 20 December.
- A dark look, and languages other than English.

## Server and access

- Ask about values from other files when a person joins a team.
- Give a clear refusal when somebody tries to rename a file that was shared from another person's files, and do not offer it.
- Let a new password be set when somebody forgot theirs, and send email.
- Do not count the app's own script files towards the requests that are allowed in a minute.
- Keep one organisation from holding both file workers with very large files.
- Run more than one server for the same data.
- Open files with new features in the version before after going back, or say clearly why they do not open. In a trial, 20 of 23 did not open until the next update. Nothing was lost. With the new chart kinds, 39 of 39 files opened in the beta. There, slides and documents with a funnel, treemap or sunburst cannot be downloaded as an Office file until the next update. The beta also refuses to undo a change from a radar, funnel, treemap or sunburst into columns.
- Let a new name wait one release before it is announced, as the contract asks. In 0.1.0-beta.1 436 names did not wait. Since 0.1.0-beta.2 they are on the list of the server for good.
- Run the drill with the real version before in the test runs, not only in the rehearsal. No test noticed that the version before could not start.
- Go back more than one version without a backup, and make backups that hold only what is new.
- Give an administrator a button to say that the clock of the server is right.
- Round the announced size in the refusal of an upload correctly.
- Describe fields of a preview to agents only when the preview is on.
- Correct the TypeScript types that ask for fields that the program fills in.
- Sharing between organisations, a hosted service and payment.

## Previews

- PDF editing: bring fonts for Chinese, Japanese, Korean, Thai, Hindi and Hebrew, so that such text can be changed. Today a change is refused when neither the PDF nor our fonts have the letters.
- PDF editing: warn before a change breaks a signature.
- PDF editing: change text that a PDF keeps inside a form object. It can be read, searched and marked today, but not changed.
- PDF editing: put watermarks, page numbers, Bates numbers and layers on any PDF. They work only in simple files.
- PDF editing: select text across two pages, and move what stands below when a paragraph gets longer.
- PDF editing: keep the tags for screen readers when files are joined.
- PDF editing: keep what somebody has typed when a colleague changes the file. These places empty their fields at every change, because the panel is made again for each revision. In this order: form values, text boxes, search words, then bookmark titles, the range of imported text, page labels, watermark, header and footer, blank page size and the names and page lists for combining and splitting files. Keep the draft above the part that is made again, as `review-controls.tsx` does, and say that the file has changed. Found by reading the code, not tried.
- Excel and PowerPoint add-ins: install them in Office. They run only as a local development pane.
- Try the editors inside other chat apps.
- Do the drill for automatic bug fixing with real agents.
