# Separate presenter and audience windows

## SL-46, SL-47 and SL-48

The presenter can start from the selected slide, jump directly to a visible slide and navigate in either window. Skip hidden slides, including in the jump choices and next preview. The audience can enter fullscreen by clicking its window. Blackout and restore apply only to the audience. Escape, closing the audience window and End show leave the original editor selection and file revision intact. This contract applies to the separate Presenter view. Ordinary single-window playback keeps its existing return to the last shown slide.

Show the current note and next-slide preview only in the private presenter console. An authorized note edit while presenting must reach the private view without requiring a slide change. Test saved notes on reopening the file. Do not copy the editor, notes, next-slide preview, private timer or controls to the audience window. Pausing the timer keeps elapsed time fixed across slide changes. Resume from that time. Stop on exit.

Keep presentation control local until the editor grants agent control for that session. Expose only the existing permitted screen fields. Verify the presenter and audience acknowledge the same visible slide, including after a jump, hidden destination refusal and blackout. Check stale requests, retries, revocation and exit on the existing session action. Do not grant a viewer control or put presentation navigation in file history.

## Browser evidence

The first trial at `050377757` closed the popup on Escape before the test sent keyup. The next trial at `27bf0ff30` matched the word “Private” in the public title despite an empty viewer note list. The corrected suite at `5fb73be0b1e6c0666d6176c4c7698c005d200ad7` uses Escape keydown and separately checks the public title and empty viewer entries. It reproduced three defects. The selection moved to slide 3, the visible slide menu was absent and the presenter retained an old note after the coauthor's change reached the editor.

At `a60807115a9fafb6d02b0258871e456e42cffaf6` seven focused suites passed 32 tests with 194 assertions. The audience entered fullscreen, skipped the hidden slide, went black, restored its slide and closed on Escape. The editor still selected slide 1. The private jump choices were slides 1, 3 and 4. The elapsed clock held its value across a jump while paused and advanced again on resume. Coedited text reached the private console and the reopened PPTX. Neither the audience nor the viewer received the notes. Independent host and native Office validation remain separate.

## Live clients

At `f813383806ffcebb52f24cc6a5cc1bb205665a5d`, two isolated browser cases passed with 179 assertions. The installed SDK, HTTP and MCP each matched 47 observations. These included private note replacement, stale changes, retry, undo, redo, viewer filtering and reopening the PPTX. Before consent the agent could neither inspect nor start the local show. After consent the audience confirmed the visible jump, blackout and return. A hidden destination was rejected. Other editors and viewers had no control. Revoking access ended the control session without changing file history.

The [session replay](evidence/sl-46-f8133838-observations.json) records only the compared values. The presenter and audience were separate browser windows on a synthetic deck. Independent hardware and Office validation remain open.

## SL-49 and CMD-DECK-ADD-INK

Laser and drawing commands affect the current audience overlay. Laser lifetime is independent of ink. Erase, blackout, slide navigation and leaving the presentation clear unsaved marks. Do not write any of these actions into the file or include laser coordinates in saved strokes. Remote session control requires the presenter's existing opt-in. A session command never saves an edit.

A presenter may explicitly save the visible ink as one editable native slide shape. Use the slide's permanent ID and the ordinary editor permission, revision, retry and undo rules. The same addInk edit accepts supplied strokes independently of an audience session. A stroke uses normalized x and y coordinates from the top left of the slide, within zero and one inclusive. Save one to 256 open strokes with at least two points and two distinct positions per stroke, at most 4096 points total. Reject malformed paths and oversized sets without partial saves. Support crossing strokes and straight vertical or horizontal lines. Retain visible red stroke geometry with no fill and no closing segment. Targeted shape content exposes the normalized geometry for supported open paths. Verify the returned PPTX, positional edits, role restrictions and undo. Native Office qualification remains separate.

Save ink takes the strokes visible on the current slide and then clears the overlay. Leave out a tap or any other mark without two distinct positions, so that one stray mark cannot stop the remaining strokes from being saved. If nothing is left to save, tell the presenter and keep the file revision. If the edit is refused, keep the overlay. Saving does not change the slide on the audience screen, so an agent command prepared before the save stays current.

## Ink command evidence

The open stroke and edge cases failed at `64146b8b5f52ce34ced4a26d33548436db76bea2`. The refusal case also passed before registration because the command did not exist. At `f5dbe8d00c9aea33fa5cf103c0f6674b2d7415fb`, 330 Decks tests passed with 1757 assertions. Reopened geometry had two independent paths, two moves and three line segments without a closing edge. Horizontal and vertical strokes on the far boundary kept their endpoints. Movement changed the inspected positions. Undo restored the original snapshot, and replay restored the moved strokes. The generated command matched the specified input digest. The Decks and Documents catalog checks passed locally. The same run still reported the separate spreadsheet listing at 46,625 characters with a limit below 46,000 on this branch. The integrated catalog needs its own check.

## Presenter ink evidence

Both browser cases failed on the absent Save ink button at `574db0728a7d` and were repeated on that product before the button was finished. The stray mark case failed at `17b770e6a2e5` because one mark dragged off the slide edge made the edit refuse every stroke, without telling the presenter that nothing could be saved. The first version also sent its own erase command through the show, so the next agent command was rejected as stale. Saving now clears the overlay directly and leaves the shared screen current.

At `9ec5ed500` eight cases in four browser suites passed with 267 assertions. The laser left no trace in the file, erased marks and marks on the slide before were not saved, one save added one revision with the drawn end points, and remote strokes were saved only when the presenter pressed the button. Not checked are touch and pen input, a save refused by a coauthor's change, more than 4096 points in the browser, and native PowerPoint.
