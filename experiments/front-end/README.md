# Can the editor be correct and smooth without React effects?

A small test, run on 18 December 2026. It is evidence for [the plan](../../docs/front-end.md), not product code. `src/` holds a tiny editor: a grid, a formula bar, a question box, changes by other people, and a server that can refuse. It has no effects and no memory hints.

Once: `npm ci` in `experiments/`. Then:

```bash
node experiments/front-end/states.mjs
```

```bash
node experiments/front-end/counts.mjs
```

```bash
node experiments/front-end/correct.mjs
```

```bash
node experiments/front-end/performance.mjs
```

```bash
node experiments/front-end/frames.mjs
```

The last three start the installed Chrome without a window, with an empty profile of its own, and close it again. Run the last two alone, because they measure time.

| Script | Question | Result | Takes |
| --- | --- | --- | --- |
| `states.mjs` | Can it reach a state that breaks a promise? | No, in all 339,148 states and 7,468,380 steps of a small version. `states.mjs full` tries 7,645,884 states and 168,632,652 steps. 16 of 16 planted mistakes are found | 30 seconds, or 15 minutes |
| `counts.mjs` | How much is drawn again for each action? | Only what shows the change. The same for 1,000 and 1,000,000 rows. All planted mistakes are noticed | 2 seconds |
| `correct.mjs` | Does it show the right thing? | Yes, after each of 1,200 random steps with real keys, clicks and scrolling. The drawn text, the pixels on the screen, what a screen reader gets, the keyboard and what the server received all agree with the ledger. 28 of 28 planted mistakes are noticed | 3 minutes |
| `performance.mjs` | Does a script notice leaks, idle work, slow keys, extra layouts and a slower version? | Yes, each one. The same code against itself gives no false alarm. The report names the function that got slower | 2 minutes |
| `frames.mjs` | Does it reach 60 frames a second? | Yes. No frame missed in 300 and none dropped by Chrome, also with the processor slowed four times | 2 minutes |

**`ledger.mjs` is the judge.** It is a short list of the texts that were typed and where each one is now. It shares no code with the editor. It also knows what each key was meant to do, so a key that does nothing is noticed.

**How the measuring could go wrong, and did.**

- Our own timer saw no missed frame, and Chrome reported one it had dropped. The copy for screen readers was made in one go. It now follows five rows at a time.
- Chrome saves up what a canvas is told, and works it off once every 70 pictures or so, in 50 ms. So drawing 240 pictures on end measured that, and a planted slowdown disappeared. The pile is now thrown away between the timed parts.
- The check of the pixels looked only for ink in the right place, so a covered decimal point passed. It now compares the shape of each text with how that text should look.
- An average over 20 letters hid one slow letter. Now the slowest counts, and a letter without a time makes the run invalid.

**What this does not show.**

- The cells hold plain text and numbers. Styles and charts will cost more.
- Time was measured on one Mac.
- It has no real text field yet, so nothing is known about Chinese or Japanese input.
- A slowdown of less than about 10% is not noticed reliably by comparing two versions once.
- Trying every state covers a few people, cells and letters. It is not a proof for every size.
