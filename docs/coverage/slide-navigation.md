# SL-37 Shape navigation

A presenter can assign a whole shape an action for a click and a separate action for a pointer hover. Expose deck.setNavigation to editors through the usual controls and typed agent interfaces. Accept at, trigger (click or hover) and action. A slide action names a slide, including a hidden slide. A return action goes to the last visited slide. A sequence names an ordered, nonempty list of slides to visit before returning to the launch slide. Passing null clears only that trigger. Keep links on individual words intact. A click action and a whole-shape click hyperlink share the same native slot.

Resolve destinations before writing. Reject unknown slides, non-slide addresses, unsupported actions and invalid shape locations without changing the deck. Persist native slide jump, last slide viewed and custom show actions with local presentation relationships. Keep other custom shows intact. Retarget retained destinations by slide identity across reordering. Inspect the current targets by reading the selected shape. Neither hover nor custom action playback can open an external resource or run arbitrary code.

During playback, ordinary advance skips hidden slides. An explicit jump can enter one. Keep playback history and custom sequence position local to that presentation. Returning without a prior slide is a no-op. Guard against automated hover loops when the next slide appears beneath the pointer. Check coexisting actions, keyboard and pointer playback, save and reopen, undo, redo, permission denial, stale edits and retry behavior.

## Engine checks

Specification 590e1f01 preceded three failures at c23cc70a. At 6eac00f3 the new deck.setNavigation edit resolves slide destinations, writes a native action and projects optional navigation on a targeted shape read. The three cases cover separate triggers, a hidden destination, the coexistence of linked words, removal and undo, missing destinations and preservation of ordered slide identities in a reopened custom show. Clearing a trigger leaves the custom show definition in the deck.

Engine, server and browser types, lint, format and 193 tests in seven files passed with 1,143 assertions. This includes the shared Decks edit registry examples for a slide, sequence and return. Browser playback, authoring, installed clients and native PowerPoint qualification remain separate.
