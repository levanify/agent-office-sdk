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

## SL-43 · Video with an independent poster

An editor adds a local H.264 MP4 and a separately uploaded PNG or JPEG poster. The editor can extract the first frame as a local poster. The poster stays visible before playback and on unsupported playback. Viewer copies keep the poster alone. The editor may inspect the dimensions, duration, playback mode, fades, trims and cues without seeing private paths, upload IDs or bytes. No linked URL, file reference or codec download is allowed.

CMD-DECK-SET-MEDIA keeps the original example, output and revision behavior. Add the optional poster upload ID, required for MP4 insertion. The revised input digest is `b6f15a4bda784e6ed69c7d2abd147cf2722808ea67e9a9fb870b38b26b4ac154`. The purpose is “Add WAV or MP4 with a poster upload, or edit a clip. Times in ms, end excluded.” The original command specification remains the historical pin.

Check [movie timing](https://developer.apple.com/documentation/quicktime-file-format/movie_header_atom) and [the video sample description](https://developer.apple.com/documentation/quicktime-file-format/video_sample_description). Store [video timing](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.presentation.video?view=openxml-3.0.1) and [the video relationship](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.videofromfile?view=openxml-3.0.1) independently from the poster. Verify the original bytes and reopened trim, poster-only viewer download, denial without mutation, shared timing with audio, and exact undo. Play the source offline in a supporting browser, inspect frames after seeking, then release the source on slide exit. Keep independent native Office playback and codec compatibility separate.

The two-second original fixture consists of eight red frames then eight blue frames. The locally installed FFmpeg generated these solid colors at 96 by 54 pixels, 8 fps, with no soundtrack, external media, encoder identification or third-party assets. The one-thread baseline H.264 encoding uses a four-frame key interval and removes supplemental metadata. The fixture SHA-256 is `2c8a2fae93e7d27534a365e6dae35856949b24b7379f3ba1b1167cde0ac2a972`. No encoder binaries are included.

## Movie file evidence

The initial red trial at `0159fdf878097a71b4fe90bb0a7936bed934dd1f` reused the ordinary picture fixture. The first implementation exposed that its PNG data is malformed. Ordinary picture and video exports both replaced that image with a blank copy. The corrected fixture uses an independently generated 96 by 54 red and blue PNG, verified unchanged by metadata removal. The old fixture remains intact. The video cases still compare the exact poster bytes and also require rejection of the malformed poster.

At `f6800b2f277156330c5934c06a54fd50125cd162` the three corrected cases failed before product changes. At `3ac72fd0aaf5800bca24f2fbc0810f906e4248a8` all 226 tests across 11 suites passed with 1,472 assertions. Types, lint and format passed. The separate catalog suite passed Decks and Docs. On this branch the existing Sheets catalog still exceeded its 46,000 limit at 46,625 characters. That remains an integration issue. Browser, transport and native playback evidence are separate.

## Offline playback evidence

The video panel case failed at `54c7c25753f1dda3e3d4d767c2fe1065cd01a500`. During repair, Chrome decoded the source but exported a fully transparent poster at the first loaded-data event. The same sample after seeking to the beginning gave the expected red first frame. The extractor now waits for the seek to complete. At `b36e3f95f56d04561fee629e5b2e4c5292f348c0`, ten tests across five suites passed with 118 assertions. The browser reloaded the saved file, sampled its red poster, took the isolated browser session offline and sought between actual red and blue frames. The movie paused at the trimmed end. Leaving the slide released the source without editing the file. No native Office player was involved.

## Movie client evidence

The two tests at `dde3bbc64efdccf6aea101d54d0cdce1d90f0f30` passed with 113 assertions. All 37 observations per client matched through the installed SDK, HTTP and MCP. They include independent cross-editor poster and movie refusals, rejected out-of-range cues, stale edits, retry, expiry, persistence after cleanup and restart, isolation, undo and redo. The typed frame includes rotation and both flip flags. The disposable databases were cleaned up. Native Office and broader codec qualification remain open.

## SL-45 · Narration consent and timing

Only an editor who may attach media can start capture on a selected slide. Require a fresh, explicit choice before each recording and keep the browser’s [device permission](https://developer.mozilla.org/en-US/docs/Web/API/MediaDevices/getUserMedia) separate. A stored grant is insufficient. Check browser support first. A denied grant, device failure or unavailable recorder must never create a slide edit or upload. Keep device control local to the user. An agent, shared presentation command, imported file or automatic slide advance cannot request permission or start a microphone or camera.

Use a visible indicator and elapsed recording time. Stop all tracks when recording ends, on cancellation, on a slide change, when closing the panel or when permissions are revoked. Discard any late grant from an abandoned request. Stop before playback review. Keep the recording local until the editor chooses to attach it. Discard removes the preview without an upload. Microphone and optional camera require clearly identified consent. Keep the existing page permissions and hosting policy. Use only synthetic media streams in tests.

The complete local recording supplies duration and a slide-relative start. Narration starts on slide entry. Attach through the authorized setMedia operation against the captured stable slide ID, including a poster for video. Reject stale or removed targets. After reordering, the recorded range and bookmarks must travel with the slide. Test playback, inspection, editing, retry, undo and role restrictions through the existing media paths and verify the reopened artifact. Use independent hardware and Office playback evidence for release qualification.

## Microphone evidence

The two narration panel cases failed at `10c4733857494ad7e3bbcfd021a43befac4ed4b0`. At `b7425601fdc7571832bb79d840eb2248d1c40860`, all 11 tests across five suites passed with 182 assertions. A generated browser tone supplied the only input. The cases covered fresh consent, denial, cancellation, active and late stream release, review before saving, no deck change before attachment, and the same recorded timing after moving the slide and reopening its PPTX. The test did not access a physical microphone. Independent hardware, camera and Office evidence remain separate.

## Camera recording contract

Choose microphone and camera explicitly for each take. Do not ask the browser for camera access until the user opts in. Reject unavailable recording formats before requesting a stream. Stop every audio and video track on cancellation and before review. Include camera only for a browser that supports combined H.264 and AAC in MP4. Keep the complete recording and a locally extracted poster separate. Attaching follows the same authorized upload and automatic timing rules as audio.

A recorder may place samples in [movie fragments](https://www.w3.org/TR/mse-byte-stream-format-isobmff/). Validate local data references and every run against its adjacent media bytes. Refuse missing or foreign tracks and incomplete ranges. Test with an isolated generated tone and a solid-color canvas stream, no physical devices or prior permissions. Reopen the exported movie and its poster after a slide move.

## Camera evidence

The opt-in camera case failed at `d8848be66cdfd3f1ddf5fcad2223644272d25bee` and passed at `b2ec62ae8d58fee4ee5fb31c688c312c203cceb1`. The microphone, camera, movie, slide builds and presentation suites passed 10 cases with 126 assertions. The generated input used a changing 160 by 90 canvas and a browser tone. Both tracks stopped on discard and before review. Neither consent carried over. Attaching the movie preserved the automatic start, full duration, dimensions and PNG frame after reordering and reopening the PPTX. Invalid fragment extents and track IDs left the revision unchanged. Physical devices, platform codecs outside this browser and native Office still need separate qualification.

## Narration client evidence

At `657025dee0cfab96f30eb98fd89814ecdaf83f51` the isolated installed SDK, HTTP and MCP each matched 33 observations. Two cases passed with 122 assertions, including uploads and PPTX downloads. The checks attached previously generated WAV and MP4 files with different cues, rejected a camera input and a stale order, and compared the results by stable ID, position and reopened file through reorder, undo and redo. The viewer received no track and could not attach one. Device access stays with the consenting local presenter.
