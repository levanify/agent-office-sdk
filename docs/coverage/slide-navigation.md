# SL-37 Shape navigation

A presenter can assign a whole shape an action for a click and a separate action for a pointer hover. Expose deck.setNavigation to editors through the usual controls and typed agent interfaces. Accept at, trigger (click or hover) and action. A slide action names a slide, including a hidden slide. A return action goes to the last visited slide. A sequence names an ordered, nonempty list of slides to visit before returning to the launch slide. Passing null clears only that trigger. Keep links on individual words intact. A click action and a whole-shape click hyperlink share the same native slot.

Resolve destinations before writing. Reject unknown slides, non-slide addresses, unsupported actions and invalid shape locations without changing the deck. Persist native slide jump, last slide viewed and custom show actions with local presentation relationships. Keep other custom shows intact. Retarget retained destinations by slide identity across reordering. Inspect the current targets by reading the selected shape. Neither hover nor custom action playback can open an external resource or run arbitrary code.

During playback, ordinary advance skips hidden slides. An explicit jump can enter one. Keep playback history and custom sequence position local to that presentation. Returning without a prior slide is a no-op. Guard against automated hover loops when the next slide appears beneath the pointer. Check coexisting actions, keyboard and pointer playback, save and reopen, undo, redo, permission denial, stale edits and retry behavior.

## Engine checks

Specification 590e1f01 preceded three failures at c23cc70a. At 6eac00f3 the new deck.setNavigation edit resolves slide destinations, writes a native action and projects optional navigation on a targeted shape read. The three cases cover separate triggers, a hidden destination, the coexistence of linked words, removal and undo, missing destinations and preservation of ordered slide identities in a reopened custom show. Clearing a trigger leaves the custom show definition in the deck.

Engine, server and browser types, lint, format and 193 tests in seven files passed with 1,143 assertions. This includes the shared Decks edit registry examples for a slide, sequence and return. Browser playback, authoring, installed clients and native PowerPoint qualification remain separate.

## Browser checks

Two missing controls at a418ed2e followed specification 590e1f01. The Format panel now edits one selected shape's trigger at a time. It offers current slide destinations including hidden ones, return and a comma-separated sequence with validation. Clearing a whole-shape click uses the same native slot as a hyperlink. A mouse must stay over a hover trigger for 180 milliseconds. Pointer departure, clicking or leaving the slide cancels that pending action. Keyboard activation and changing slides use the transformed bounds of the displayed shape.

The browser showed the canvas surrendering focus to the page when a hidden slide went black. Keeping focus on the presentation allowed the next key to restore that slide. Four cases across two browser files passed with 22 assertions. They exercised the click to a hidden slide, blackout and return, backward and forward stepping in a hover sequence, resuming ordinary advance, invalid destinations, saving a sequence, replay after reload and the existing text and external link behavior. Browser types, lint and format passed and the test host was removed. This covers ordinary full-screen playback. Separate presenter windows and native PowerPoint have no qualification from these cases.

## Installed clients

At 1b16bfb4 the new client case passed on its first run. The installed SDK, HTTP and MCP reported the same click and hover actions. The editor could inspect and change a sequence while the viewer retained read access and the outside workspace had none. A missing member failed atomically. The stale exact revision was refused and a repeated request returned the original change. Undo and redo restored the expected triggers. The new case and the existing hyperlink case passed with 96 assertions. Server types, lint and format passed and the temporary host was removed. This does not cover concurrent deletion during sequence editing or use in a native slideshow.

## Shared command and editor checks

The protected command record at 4af5877c binds the existing setNavigation behavior to CMD-DECK-SET-NAVIGATION and SL-37. The raw editor builder at b7e2e14f is used by the Format panel. The exported DeckEdit union at b032dec4 is exercised on a fresh three-slide fixture with click, hover and return. Using one shared identifier generator across the edits corrected an initial fixture that had allocated the same slide ID three times.

The local typed trial and the shared Decks edit registry passed 77 tests with 607 assertions. The three registry examples target the prepared title on the first slide and exercise a click jump, hover sequence and return. Both browser cases passed through the builder, including saved playback after reload. Engine, browser and server types, lint and formatting passed. The separate SL-38 playback failures at 561c15c4 remain pending. Native qualification remains open.
