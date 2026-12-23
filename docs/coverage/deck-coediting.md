# SL-51 Coauthoring

People who edit a deck already see each other's selection on the slide and in the slide list, and their changes meet in one saved order. An agent could change shapes, but nobody saw where it worked and it could not see where others work. This unit closes that gap with the selection commands that spreadsheets and documents already have, and checks that presence never decides a saved position.

## Command

join, observe, select and leave of session also take a deck. A signed-in editor or that person's writing agent joins with baseRevision and a selection: a slide, a shape or a table cell, by its usual address, such as Slide 2/Title 1. The reply has the status selecting, the session, its sequence, its expiry, the file revision, the caller's current selection and the other people with their selections. observe reads them again. select moves the selection with the latest sequence and revision. leave removes it at once and answers left. A session ends after 30 seconds without a move, when its connection ends or when the person may no longer edit. It uses the same leases, limits, retries and refusals as spreadsheet and document selections.

The published reply for a server with decks alone stays one object whose status says which fields to expect, so that a client that knows only presentations keeps reading its own replies.

Resolve the selection once to permanent IDs, so that it follows a shape that is renamed, grouped, ungrouped or reordered, and a slide that moves. Clear it when the shape or slide is deleted. Undo does not restore it without a new move. Refuse a missing place, speaker notes, a stale sequence and a stale revision, and keep the prior selection. A viewer, a reader token, another connection and another organisation cannot join, move or read a session.

Presence is never saved. Joining, moving and leaving make no revision, no history and no hold, and a selection of one person never moves or locks a shape. When one person moves a shape while another selects a different one, both see the final positions of the saved file. When both move the same shape from one revision, the second is refused and reads again.

The outline in the editor uses the existing presence marks. The private presenter session keeps its own commands.
