# SL-39 Object motion

The editor and agents use deck.setBuilds to replace a slide's ordered list of object builds. Each build names a whole shape or group on that slide, its phase, durationMs and optional delayMs. Entrance fades in, emphasis pulses to 115 percent then returns to the original size, and exit fades out. Builds run in order including their delays. Reorder by resubmitting the same targets in the new order. An empty list removes the supported timeline. Reject missing targets, cells, different slides, invalid intervals and unsupported imported timings without altering them.

Write editable native timing elements using shape numbers. Preserve targets across export and reopening. Deletion must not leave activities targeting a missing shape. Check undo, redo, exact revision conflicts, workspace boundaries, permission refusals and safe retries. Preserve other page settings and slide order.

A targeted shape read returns its own ordered builds including their start times. Append /at 250 ms to inspect that shape a quarter of a second into playback. An exact existing shape name always wins. Permanent IDs are available to resolve ambiguous names. Hide non-visible objects according to the ordinary role projection. Do not add motion details to aggregate or legacy reads. Use the same deterministic progress calculation in playback and inspection. Before the first entrance the shape is invisible. Finished exits stay hidden. Group builds affect all members together. At the end of an emphasis the scale is exactly one. Seek and playback do not mutate the saved presentation.

## Engine checks

After specification a2d8fff9, three cases failed at e39616c7. The first supported implementation at f30cec4c reopens the generated native timing, reorders grouped builds, reverses and replays those changes, and computes visibility and scale at a requested time including on a child of the group. A literal shape name ending in the time syntax wins. A permanent shape ID still allows an unambiguous read. The hidden shape case refused a viewer and allowed the editor. Unsupported imported timing survived a refused edit.

A slide accepts up to 256 builds. Durations range from 2 to 60,000 milliseconds, delay from zero to 60,000. Pulse takes two equal halves, so its duration must be even. Unsupported imported timing remains read-only. Engine, browser and server type checks, lint, formatting and 212 tests with 1,225 assertions in seven files passed. Browser playback, installed clients and native Office validation remain separate.

## Client checks

The public typed DeckEdit case applied entrance and emphasis, checked the peak at 500 ms after undo, redo and reopening, and kept the original build when an uneven pulse duration was refused. An installed SDK, HTTP and MCP agreed on a 300 ms midpoint, replay of the same request, revision conflicts, workspace isolation and viewer read versus mutation rights. Both new trials and the existing navigation client trial passed on their first combined run with 108 assertions. Server type checks, lint, formatting and isolated host cleanup passed.

## Full-screen authoring and playback

The browser trials at eebd0197 found neither an Object motion panel nor a build slider. Format now lists builds in order, with their intervals, and supports choosing a shape or group, effect, duration and delay. Earlier, Later and Remove resubmit the resulting list through the typed editor builder. Build playback uses the same motionAt calculation as inspection. It transforms child drawings about the group center and applies the same matrix and visibility to the links.

Testing exposed a race when pressing Home before the first frame, and a stale link overlay after End. The clock now handles both endpoints directly and the overlay subscribes to frame changes. In the final run, eleven tests across five files passed with 86 assertions. Browser types, lint and formatting passed. A reloaded presentation played the reordered builds. At the start the sampled canvas pixel was white and the hidden link was absent. At the end the pixel was red and the link worked. Replay kept the saved revision. The temporary host was removed. Native Office, separate presenter window motion and broader animation support remain open.
