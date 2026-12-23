# DO-57 · Selections of other people in a document

Two people already edit one document at once. Changes to different places
merge, conflicts ask, undo keeps the work of others, and the editor draws the
caret and name of each person. Two things are missing.

## A caret stays beside its words

A browser reports its own caret. The server passes that place on and never
changes it, so a hidden tab or a slow line leaves the caret at an old offset.
On every saved change the server now moves the places of the others.

- Text added or removed before the caret in its paragraph shifts the caret.
  Text added exactly at the caret goes behind it.
- A split, a join or a paste that carries the words into another paragraph
  takes the caret along.
- New, moved or changed paragraphs elsewhere leave it alone.
- If its words are replaced, the caret stands where the new words begin. If
  its paragraph goes, the caret goes too, until that person selects again.
- The caret of the person who made the change is not moved. Their browser
  has already counted the change.

## An agent shows what it works on

The spreadsheet commands `join`, `observe`, `select` and `leave` of
`session` also take a paragraph of a document or words in it, such as
`paragraph 3 "net debt"`. The limits stay the same. An editor role, a current
revision and the sequence number are needed. A session ends after 30 seconds
without a new selection. A selection adds nothing to the history or the file.

The reply names the selection and the other people by document address after
each change. A viewer, an outsider and another signed-in session cannot join
or read a session.

## Acceptance

Keep a caret beside the same word while another editor inserts paragraphs,
types before it, splits its paragraph and deletes it. Repeat the agent
session with the installed SDK, HTTP and MCP. Two browsers show the caret of
the other editor beside its word while its own tab stays in the background.

The first version of the session test let a viewer join the company after the
agent had started. A change of access ends all live selections of a company,
so that test could never pass. The tests now stand in `document-carets` and
`document-selections`, and the people join first.
