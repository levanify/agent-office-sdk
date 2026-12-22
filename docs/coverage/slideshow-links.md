# SL-36 Links during a presentation

Use the same authorized deck.setHyperlink edit for whole shapes and selected text. Keep the target on just the chosen run. Preserve its neighbours, support removal, and reject invalid addresses and missing slides. Show the current target in the editor, through typed inspection and on the saved slide. Check changes, undo, redo and Office package relationships.

During playback a link on words or a shape must follow its destination once. Clicking elsewhere keeps ordinary slide advance. Align links with rendered text and shapes when slides are scaled or letterboxed, carrying group transforms and clips through to link hit areas. Let a link on specific words take precedence over a link on the enclosing shape. Focused links must work from the keyboard. Keep links inactive when blacked out or at the end of the show. Follow only existing slide destinations and permitted web, email or telephone addresses. An external destination needs an explicit activation and must not receive the opener or referrer. Never run embedded actions or unsupported protocols.

Use synthetic slide decks and a local-only destination. Compare browser behavior with exported and reopened files, current targets after live edits, and installed SDK, HTTP and MCP requests. Keep role limits, stale edits and restricted-host behavior intact.

## Presentation checks

The two browser failures at 96c9a491 followed specification 4434a6d1. At 2add8b93 both pass. A word linking to slide 3 sits inside a shape linking to slide 4. A pointer click on that word reaches slide 3, while focusing the shape and pressing Enter reaches slide 4. An MCP edit retargets the word to slide 2. Removing its link lets the same click reach the shape target. A click outside any link advances one slide. Blackout hides the links. A local web destination opened once with no opener or referrer and the slide stayed put.

The focused run passed 125 tests in six files with 548 assertions. It covered live edits, text rules, link undo, returned files and two browser suites. Browser and server type checks, lint and format passed. The disposable host was removed. The presentation uses the existing link instructions and viewport dimensions. Nonrectangular whole shapes use their transformed rectangular bounds. Native PowerPoint, broader layout cases and release qualification remain separate.

## Targeted hyperlink reads

On a targeted content read of a deck shape or table cell, expose eligible hyperlink destinations in an optional hyperlinks list on the text entry. Return the destination as to and any tooltip as tip. A whole-shape target has no part. For linked words, part contains the inclusive from offset and exclusive to offset in the returned text. Count paragraph boundaries once. Coalesce adjacent runs only when both destination and tooltip match. Report slide destinations as their current Slide N address. Omit missing targets and unapproved protocols. Keep aggregate and original-history reads compact. Use the same role-filtered deck as the read itself, including speaker note and hidden-content restrictions.
