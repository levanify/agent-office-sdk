# SL-42 and SL-44 · Play a trimmed audio clip

An editor uploads a local PCM WAV through the host for this deck. The same setMedia command accepts a slide address plus the upload ID for insertion, or an existing media shape address for editing playback. An upload cannot replace an existing shape. A missing, expired or foreign upload, malformed audio, unsupported timeline or invalid trim must leave the deck unchanged.

The default clip plays on click from zero to its full duration. Automatic playback starts on entry if allowed by the browser. Always provide a manual play control. All times are integer milliseconds. The playable range includes startMs and excludes endMs, both measured from the start of the source. The fades together must fit. Named cues belong inside the range. Omitted settings retain their previous values. Pausing preserves position, seeking stays inside the clip and does not emit skipped cues, and leaving the slide stops playback and releases the source. Repeat playback must work.

Inspect a specific shape to obtain the format, duration, mode, range, fades and bookmarks without file paths or bytes. A viewer's clean copy cannot include the original track or private cue text because it can contain material outside the clip. Keep the visible poster for this role. Verify uploads, retries, denied roles, competing edits and undo through the installed SDK, HTTP and MCP. Check the rendered editor and actual browser playback separately.

Check the exported PPTX and reopen it. Retain the original track, poster, both media relationships, drawing number, audio timing and other builds. Test deleting and restoring the object and trimming it again. Microsoft documents [slide audio](https://learn.microsoft.com/en-us/office/open-xml/presentation/how-to-add-an-audio-to-a-slide-in-a-presentation), [the common media timing node](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.presentation.commonmedianode?view=openxml-3.0.1) and [media trim, fade and bookmarks](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/5e1b21c6-979f-45c5-8a46-fbef53a6e80a). The native trailing trim counts back from the source end. Preserve unknown media and timing structures. Playback and round trips in independent Office installations remain separate release checks.

## Engine evidence

The three cases in `packages/checks/src/decks/audio-track.test.ts` failed on insertion at `b2bd188e1fdc9dd255598005ddcb10b6cff3ebd1`. At `57e5db1db1e5a33aa5473318d858235de091194d` the three passed with 95 assertions. The focused ten-suite run passed 222 tests with 1,424 assertions, including the shared edit trial and returned-file checks. The engine, server and browser types, lint and formatting passed. The original source is a synthetic two-second, 8 kHz mono PCM WAV. These cases inspect the actual PPTX, the reopened deck and the clean download. Browser playback, transport comparisons, independent native playback, scale and combined release gates are separate checks.

## Browser evidence

At `6c8ba5c12ba762cca52bff29c3b3dd5b1760c710` Chromium found neither a slide audio control nor a player. At `bca226ece377a059c4b37f6c516eeee31d60f632` an isolated two-second WAV demonstrated that the default resource policy rejected the local media URL. The application now permits only blob URLs for media. The test compares every other directive to the previous policy.

At `cf5f5cef2ede13c263768d83eb7b272f31e85969` ten tests in five suites passed with 159 assertions. Chromium inserted a WAV through the local upload host, set trims and fades, rejected a bookmark on the excluded end, saved a valid cue, reopened the panel and removed the cue. The player test observed a cue during playback, pause, gain during the fade, both seek bounds, repeat playback, a cleared media source and a paused player after leaving the slide. The browser cannot guarantee autoplay without a user gesture. The manual control remains available.

## Client evidence

The initial client fixture at `abb6012bff35e58417d40461620297de8552b2d5` had the default loopback upload origin instead of its assigned listening port. The corrected trial at `0f4ee91749b264cbb57b33183cbeba108ec91f73` passed both cases, with 89 assertions. The offline installed SDK, HTTP and MCP matched all 29 observations per client. This includes upload ownership and expiry, retained media after cleanup and restart, viewer restrictions, mixed-edit rollback, stale revision, retry, undo and redo. The disposable service reported successful cleanup. These are synthetic local comparisons.
