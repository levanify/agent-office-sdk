# SL-38 Slide transitions

Use the existing deck.setSlide operation, its supported native effects and its speed and advance settings. Expose the saved values through slide inspection, the Format panel and the exported presentation. The audience window already plays these effects. Ordinary full-screen playback should use the same timings and effects for the slide and its links.

On entering a slide, use its fade, push or wipe transition at the chosen speed. Slow takes 1,000 milliseconds, medium 650 and fast 350. Do not run an animation for None, unsupported effects or reduced motion. Keep timers separate from visual motion. Use the saved automatic advance interval and continue to omit hidden slides during ordinary advance. Blackout, manual navigation or leaving a slide must cancel that slide's pending advance. Returning from blackout starts a fresh interval. Loading or playing a presentation must not edit the deck.

Check a native effect chosen in Format, replay in a browser with and without reduced motion and compare the saved slide and revision before and after. Test automatic advance after a manual jump, timing changes, removal, undo and exported file reopening. Keep imported effects not replaced by the user.

## Focused checks

The two browser cases failed at 561c15c4 after specification a8d9a3b2. The selected fade reached the saved presentation but there was no full-screen animation. A timed slide remained on screen. Implementation 0c1e3f91 shares a transition player between the ordinary presentation and audience window and attaches each automatic advance to the lifetime of its slide.

Eleven tests in five files passed with 105 assertions. The browser checked the saved fade and duration, a timed jump past a hidden slide, push and wipe keyframes, manual navigation, blackout and reduced motion with continuing timed advances. Existing SDK cases covered undo, redo and file reopening. A server case exercised setting and clearing timings through HTTP and MCP. Browser type checks, lint, formatting and disposable host cleanup passed. The native PowerPoint and multi-window visual checks remain open. This implementation uses the existing three effects and speed presets.
