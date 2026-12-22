# SL-38 Slide transitions

Use the existing deck.setSlide operation, its supported native effects and its speed and advance settings. Expose the saved values through slide inspection, the Format panel and the exported presentation. The audience window already plays these effects. Ordinary full-screen playback should use the same timings and effects for the slide and its links.

On entering a slide, use its fade, push or wipe transition at the chosen speed. Slow takes 1,000 milliseconds, medium 650 and fast 350. Do not run an animation for None, unsupported effects or reduced motion. Keep timers separate from visual motion. Use the saved automatic advance interval and continue to omit hidden slides during ordinary advance. Blackout, manual navigation or leaving a slide must cancel that slide's pending advance. Returning from blackout starts a fresh interval. Loading or playing a presentation must not edit the deck.

Check a native effect chosen in Format, replay in a browser with and without reduced motion and compare the saved slide and revision before and after. Test automatic advance after a manual jump, timing changes, removal, undo and exported file reopening. Keep imported effects not replaced by the user.
