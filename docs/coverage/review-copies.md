# DO-62 · Reconcile several returned Word copies

Each copy that comes back becomes its own draft against the version it
was downloaded as. The first merge publishes what does not overlap. The
next copy then stops at the places both reviewers changed and shows the
original, the published and the returned words, with the name of the
other reviewer. An agent may suggest a choice, a person decides. History
keeps every copy under the person who sent it, together with each place,
the choice and who made it. The words that were not chosen stay in the
review of their draft.

Word copies already used this path, which also serves spreadsheets and
decks. No product change was needed. A new case proves it for two Word
copies.

Two things remain open. Copies are reconciled one after another, so the
review of a copy does not warn that another waiting copy changes the
same place until one of them is merged. Showing all waiting copies side
by side needs a new field in the shared draft reply and a review page
for it. Copies that were really edited in native Word are unchecked.

Checked on 7180f07e1695f7cb870dcaf531ab6bcc1197db49.
The case returns one copy over HTTP and one over MCP, and tries both
choices.
