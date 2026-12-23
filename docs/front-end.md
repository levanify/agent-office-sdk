# The front end: correct, fast and simple

Written on 18 December 2026, before the building began, and kept up to date with it. [status.md](status.md) says what exists and how far it is proven. A [throwaway editor](../experiments/front-end/README.md) has tested the main ideas in real Chrome.

## In short

1. **No React effects, anywhere.** There is no exempt folder. Almost everything people use them for has a simpler and safer way.
2. **React draws what surrounds the file. The file itself is a canvas,** drawn at most once for each frame of the screen.
3. **60 frames a second is a limit, not a hope.** A change that misses it fails the build.
4. **Right comes before fast.** The editor's behaviour is checked in every state it can reach. Then a script uses it in real Chrome and looks at the screen itself after every step, down to the colour of the letters.
5. **A slowdown is traced to its cause.** Nobody raises a limit, hides the delay or skips the work.

## No effects

An effect is code that React runs after drawing. The common mistakes come from using one to keep two things in step: a copy of a value that is one step behind, a screen drawn twice, a listener that never stops. [React's own guide](https://react.dev/learn/you-might-not-need-an-effect) says that most are not needed. BetterOffice calls `useEffect` 562 times and Univer 345 times, so agents would see it as normal.

| You want to | Do this |
| --- | --- |
| Show something that follows from other values | Work it out while drawing |
| React to a click, key or paste | Do it in the event itself |
| Start again for another file | Give the component another `key`. React throws the old one away |
| Follow something outside React, such as the open file | `useSyncExternalStore`, inside one of our hooks |
| Attach to something on the page, such as a canvas | A [ref function](https://react.dev/reference/react-dom/components/common#ref-callback) that returns its own clean-up |
| Load data | The connection loads it when the file is opened. A component never asks the server |

We wrote a small editor this way: a grid, a formula bar, a question box, live changes, refused edits and a picture for the screen. It needed no effect and no memory hints. A lint rule refuses `useEffect`, `useLayoutEffect`, `useInsertionEffect`, `useEffectEvent`, `useImperativeHandle` and class components, under any name.

**For developers who use our SDK** there is one place where an effect would be tempting. They want to jump to another cell of a file that is already open, or sign the person in again. If that were a prop, something would have to notice that it changed. So these are methods, called in the event that asks for them: `office.open(id, place)` and `office.signIn(token)`. Props only say what is there from the start.

## Where state lives

| State | Where | Who may change it |
| --- | --- | --- |
| The open file | One object for each open file, outside React | Only edits, through the one path that every edit takes |
| What the person is doing: looking, typing, choosing, answering | A list of states and events in `editor/states/`. It is a plain function with no page and no React | Only events |
| A panel that is open, a tab that is chosen | `useState` in the component that shows it | That component |

A component asks for exactly the part it shows. **Only components that show a changed part are told.** So when someone else fills 5,000 cells that are not on the screen, React does nothing at all.

The states are a list because scattered true and false values allow combinations that make no sense, such as typing and not having the lock.

**What the server has confirmed, and what a person typed, are two different things.** The screen shows the confirmed values, with the person's own waiting texts on top. A waiting text is never written over a confirmed value. Each has a number that it keeps for life, and the server's answer names that number.

**Answers may overtake each other.** Somebody types 7 and then 9 in one cell. If the answer to 9 comes first, the 7 is still waiting, and our small editor drew it on top of the confirmed 9 for a moment. So every message also says how far this browser's own edits are included in its numbers. Only later ones are drawn on top. Each request for a lock has a number as well, so a lock that was meant for an attempt that the person gave up does not open the next one. Units 1.5 to 1.8 build this, and [known-gaps.md](known-gaps.md) has both cases.

**An answer names the revision that its values belong to.** A value that is older than what the screen has is ignored, and the stream of changes has no gaps. Otherwise a slow answer could put an old number back.

**A typed text takes its lock with it.** The server keeps a cell for somebody for two reasons: they are typing there, or it has not yet decided about a text of theirs for that cell. Leaving the cell ends only the first. So nobody else can type there while a text is on its way, also not when the person starts to type there again and presses Escape. Our small editor had given that cell back too early, and its pretend server hid it, until a reviewer read both.

| The server says | What happens |
| --- | --- |
| Accepted | The confirmed value arrives, and the waiting text goes |
| Refused, or the cell is locked or deleted | The waiting text goes, so the old value is back everywhere. The typed text becomes a question: leave it out, or type it again |
| Nothing, because the connection is gone | The text keeps waiting. When the connection is back, all waiting texts are sent again under the same numbers, so nothing is done twice |

Questions wait in a line. One appears only when the person is not typing, as a real dialog that holds the keyboard. A stray Enter answers nothing. An earlier version of this test showed a refused number as if it had been saved. A reviewer found it. In a financial model that is the worst thing an editor can do, so it is now checked in three separate ways. The last review round found a smaller one of our own: the Escape that ends typing also closed a question that had just appeared, and nobody had read it.

## How a frame is made

Scrolling or typing asks for a picture. All requests within one frame become one drawing, and only if something on the screen has changed. The canvas draws only the rows on the screen. Calculation runs in a worker, so it cannot hold up the picture. The copy for screen readers follows when scrolling has rested for 8 frames, five rows at a time. All rows at once cost one frame, which our own timer did not notice. Chrome's report of what it really showed did.

Where the view is, the canvas and the drawing code belong to one object that is made when a file is opened, and not while React draws. So a drawing that React throws away leaves nothing behind, and two views of one file do not disturb each other.

We compared the choices on a screen of 1,600 by 900 points with 840 cells, in real Chrome, at double sharpness. Each ran for 300 frames:

| Way | Frames missed | Our work for each frame |
| --- | --- | --- |
| **One canvas, React around it** | 0, also when slowed 4 and 6 times | 2 to 3 ms. At most 7 when slowed 6 times |
| The same, while scrolling, resting, typing, and 200 cells changed by others every 7 frames | 0, also when slowed 4 times | 2 to 3 ms. At most 4 |
| Every cell is a React element | 0, also when slowed 4 times, but then Chrome dropped 1 | 1 to 3 ms, and more of Chrome's own |
| A calculation of 80 ms in the page | 37 | |
| The same calculation in a worker | 0 | |
| Measuring every text again for each frame | 139 | 30 ms |

So React would have been quick enough for plain cells. We choose the canvas because the same drawing instructions make the PDF and the picture that an agent checks, and because it leaves more room for styles and charts. The two big dangers are elsewhere: calculating in the page, and measuring text while scrolling.

## The rules, and who checks each one

| Rule | Checked by |
| --- | --- |
| No effects, no class components | Our `no-effects` |
| Only hooks touch the page. Components only describe it | Our `page-in-hooks` |
| No question to the live view while drawing, outside `usePart` and `useRead` | Our `fresh-view` |
| A value has one owner. No copy of a prop in state | Our `one-owner-of-state` |
| No hand-written `memo`, `useMemo` or `useCallback` | Our `no-hand-memo`. [React Compiler](https://react.dev/learn/react-compiler) does it, and does not forget one |
| No `&&` before something to show, because a stray 0 would appear | Our `plain-conditions` |
| Nothing waits for something it does not need | The count of requests that wait for another, [below](#performance-checks-in-every-build). A lint rule for this refused correct code, where the order matters, so we dropped it |
| Code for every cell or frame creates no objects | Our `hot-code`. Only in files marked `.hot`, and a file gets that mark when a measurement shows that it needs it |
| Timers and listeners stop when the file closes | Our `use-lifetime` |
| Editors load only when such a file opens | Our `import-map` |
| [Drawing is pure](https://react.dev/learn/keeping-components-pure): the same input gives the same picture, and nothing else happens | Oxlint: `purity`, `immutability`, `globals`, `refs`, `set-state-in-render`. Development runs in strict mode, which draws everything twice |
| Hooks are called in the same order every time | Oxlint: `rules-of-hooks` |
| No component is defined inside another. Lists have real keys, never the position | Oxlint: `static-components`, `no-unstable-nested-components`, `jsx-key`, `no-array-index-key` |
| No new object as a default or as a shared value | Oxlint: `no-object-type-as-default-prop`, `jsx-no-constructed-context-values` |
| No raw HTML | Oxlint: `no-danger` |
| Every control has a name and works with the keyboard | Oxlint's `jsx-a11y` rules, and browser tests |
| A component that the compiler cannot improve is an error | React Compiler in its strict setting, in the check only. The release build uses the [recommended setting](https://react.dev/reference/react-compiler/panicThreshold), which skips such a component and does not fail |

Our eight are written and tested in [experiments/agent-rules](../experiments/agent-rules/README.md). The small editor passes the ones that fit it, with five rules about places and packages switched off. The rules of Oxlint and the compiler come from their documentation. We have not run them yet, and unit 0.1 does.

### Vercel's list

[Vercel's React guide](https://vercel.com/blog/introducing-react-best-practices) has 70 rules in eight groups. This is what we do with each group:

| Group | Here |
| --- | --- |
| Waiting in a row (6) | Followed, by the count of requests that wait for another |
| Download size (6) | Followed. Editors load when needed, and start to load when the pointer rests on a file. Our own apps add no tracking scripts |
| Work on a Next.js server (10) | Do not apply. Our pages are drawn in the browser. Two ideas still hold on our server: check access in each action, and keep no shared state |
| Loading data in the browser (4) | Followed, without their library. One connection loads each thing once. Scroll listeners never block scrolling |
| Drawing again (15) | Followed, apart from those about effects and hand-written memory, which we do not have |
| Drawing on the page (11) | Followed where they apply. Those about pages drawn first on a server do not |
| Faster JavaScript (14) | Followed in code marked `.hot`. **One is not:** keeping results in a list shared by the whole page. Two open files would mix, so such a list belongs to its file |
| Advanced (4) | Not needed. They repair problems that effects create |

## How we know it is correct

Three checks look at the same editor in different ways. Each has been tried, and each noticed the mistakes we planted. All of them compare the editor with a **ledger**: a short list of the texts that were typed and where each one is now. It shares no code with the editor, so one mistake cannot hide in both. It also records what the person **meant** to do: a letter, a deletion, a choice, a cancel. So a key that does nothing is noticed, and not only a wrong result.

**1. Every state is tried.** The states are a plain function, so a script can walk through all of them, with the real code. For a few cells, letters and people that is 339,148 states and 7,468,380 steps, in half a minute. The larger version has 7,645,884 states and 168,632,652 steps. It takes a quarter of an hour, so it runs every night. After each step it checks our promises:

- every text that was typed is in exactly one place: in the field, waiting, saved or in a question
- every letter arrives, in the right cell
- nobody types in a cell that someone else holds
- nothing is shown as saved that is not
- there is always a way out

It finds all 16 mistakes that we planted. Among them are the ones that earlier versions missed, such as letters that get lost while somebody else holds another cell.

**2. The screen itself is judged.** A script uses the editor in real Chrome, with real keys, clicks and the mouse wheel. A pretend server accepts, refuses, holds cells, deletes them and goes away. After each of 1,200 random steps, these must agree with the ledger. The list for screen readers is read whenever there is a question, and now and then in between:

| What | How it is checked |
| --- | --- |
| The text that was drawn | Each command to draw a piece of text, its edge and its exact place. Every picture counts, also one that was there for a single frame |
| **What can be seen** | A photograph of the screen, after things have settled. In each cell there must be ink where the text belongs, from edge to edge, with enough contrast to read. An empty cell must be empty, and only the chosen cell is marked |
| What a screen reader gets | Chrome's own list of what it tells one: every cell, which is chosen, and only the question while there is one |
| Where the keyboard is | In the grid, or in the question |
| What the server received | Every text, under its number, once |

In 1,056 photographs everything agreed. The check compares the shape of each letter with how that text should look, so a covered decimal point is noticed as well, and so is a row that is only half visible. It notices all 28 planted mistakes, such as text in the colour of its background, something painted over two columns, a click that lands one row too low, a question that nobody can see, and a wrong picture that is there for one frame.

It also found three real faults in our own small editor that no one had planted. A click that brought up a question took the keyboard away from it. "Type it again" could be pressed while somebody else held the cell. And one Escape did two things at once, as told above.

**Where this check is still weak.** A photograph shows the end of a step. Something that is drawn right and painted over in the same frame is only caught if it stays. The question and the formula bar are checked for their edges and their contrast, not letter by letter as the grid is. A reviewer wiped out the amount in a question, and the check said nothing. Both are K28 and K29 in [known-gaps.md](known-gaps.md), and unit 1.7 closes them.

**What the small editor cannot show yet.** It has no real text field, so it cannot replace a selection, undo inside the field, paste, or take Chinese and Japanese input. Unit 1.7 adds each of them to the ledger as an intention of its own: insert, delete, replace, select, compose, paste, shortcut and cancel. It is not finished before planted mistakes in each one are noticed.

**3. Office is the judge of the rest.** Whether a number is right, and whether a page looks as it should, is decided by [comparing with Office](implementation-plan.md#14-how-we-test). Browser tests cover whole tasks, by mouse and by keyboard. Every night the real editors are [used at random](codebase.md#seeing-it-work).

### What "formal verification" means here

| Question | Can it be proven? |
| --- | --- |
| Can the editor reach a state that breaks a promise? | **Yes, for a small version of it.** Every state with a few cells, letters and people is tried, with the real code and not a drawing of it. Most mistakes of this kind show up in small cases. It is not a proof for every size |
| Does live editing end the same for everyone? | **Yes, in the same limited way.** [Unit 1.8](build-units.md#18-live-editing-your-review) tries every order of a few edits, a lost message and a change of server |
| Does the amount of work grow with the size of the file? | It can be **counted** exactly. A count never depends on how busy the computer is |
| Is it fast? | **No.** Time depends on the computer. It can only be measured, again and again, against a limit |

## Performance checks in every build

We use what Chrome's developer tools use, through the same connection, so a script sees what a person would see there.

**Counts.** They do not depend on how busy the computer is, so they never fail by chance. Each is the most that is allowed. Less is always fine:

| What | Limit | Tried |
| --- | --- | --- |
| Components drawn again for each action | Choosing a cell: the two cells in the copy for screen readers, the formula bar and the part that takes the keys. A letter: the formula bar. Enter: the formula bar and one cell. Scrolling: none. Coming to rest: five rows in a frame | Yes |
| Pictures for each action | One when something on the screen changes, one for each frame of scrolling, and none when the server only confirms | Yes |
| The same with 1,000 and with 1,000,000 rows | Equal | Yes |
| 5,000 changes that are not on the screen | Nothing is drawn, in React or on the canvas | Yes |
| Page layouts for a letter | 2, for the worst of 20. An average would hide one slow letter | Yes. It was 1 |
| Left behind after opening and closing 40 files | No page element, no listener, under 200 KB | Yes |
| Downloads | 30 KB of our code with only a chat. Each editor has its own limit | With unit 1.7 |
| Requests that wait for another | Only the ones on a short list. Nothing is asked twice | With unit 1.12 |
| Things that move on the page by themselves while it loads | None | With unit 1.12 |

**Times.** They run on this Mac, alone, with the processor at full speed and slowed four times:

| What | Limit | Tried |
| --- | --- | --- |
| Scrolling, and scrolling with typing, resting and changes by others | No frame missed in 300, by our own count and by Chrome's report of what it showed. Every picture finished. The first frame after a pause has its own limit, 50 ms | Yes, in the editor: 0 of 298 missed, the first after 33 to 40 ms |
| The same with a quarter of the processor | No frame missed while scrolling. At most 30 of 300 while another person changes ten cells a second. The first frame after a pause has 100 ms | 0, and 2 to 8. The first after 34 to 54 ms |
| A letter on the screen | 50 ms, for the slowest of 20. All 20 must have been timed | Yes. The slowest took 18 |
| [Any click or key](https://web.dev/articles/inp) | 100 ms for the slowest. Google calls up to 200 good | With unit 1.7 |
| [Long frames](https://developer.chrome.com/docs/web-platform/long-animation-frames) | None over 50 ms, apart from opening a file | With unit 1.7 |
| Work while nobody touches anything | 5 ms in each second | Yes. It was 0.3 |
| Opening the largest model | 5 seconds. The frame around it within 1 | With unit 1.6 |
| Opening a folder with 500 files, in a workspace with 50,000 | 100 ms for the slowest of 20, until the screen is full. 300 ms until the last row | Yes: 28 to 65 ms, and up to 141 |

**Why the first frame after a pause counts by itself.** A processor that had nothing to do for half a second wakes up slowly. We ran a fixed calculation on a blank page, without any of our code: 15 to 18 ms right after a pause, and 7 ms later. So the first frame can be late whatever we do. It has the limit of a typed letter, and all the others may not miss one. It counts until it is drawn, not until its frame begins.

**Long lists.** Only the first 60 rows are drawn with the click, and React draws the rest in the background. When all 505 rows came at once, every folder opened was slower than the one before, up to 207 ms, until Chrome had cleared the old rows away.

**Two faults in our own counting.** A reviewer delayed one frame by 15 ms and let the next one catch up, and our count said that none was missed. It also took 285 pictures out of 300 as good enough, and did not see a part that was drawn a second time one frame later. From unit 1.6 on, every gap counts by itself, missing evidence means "not decided", and counting goes on until nothing more is planned. They are K30 to K32 in [known-gaps.md](known-gaps.md).

**If the computer was busy, the answer is "not decided".** An empty page is measured before and after. If that misses frames too, the run says nothing about us. It is repeated, and is never counted as a pass.

**Compared with the main branch.** A limit does not notice a slow decline that stays inside it. So both versions run in turns, in the same browser, and the change fails if it is more than 5% slower and chance cannot explain it. Two things are compared: drawing the picture, and using the whole editor, with React, for a fixed list of actions.

| Tried | Result |
| --- | --- |
| The same code against itself, 8 times for each | No false alarm. The difference was up to 8% |
| Drawing 15 of every 100 rows twice, 4 times | Noticed every time, as 12 to 14% slower |
| Each cell for screen readers does a little more, 4 times | Noticed every time, as 36 to 39% slower |
| Which function was to blame | Named first in the report |

So 5% is where a change starts to fail, and about 10% is what one comparison reliably notices. Something between the two can slip through once.

Several small steps would each pass. So every night the main branch is also compared with the last release, with the same rule.

A limit can be lowered by anyone. Only you can raise one. These limits are on [the protected list](factory.md#what-an-agent-may-do-alone).

## When something gets slower

The failed check saves its recording, names the functions that grew, and prints the command that repeats it. An agent then works in this order:

1. **Repeat it** with the same measurement. If it does not repeat, find out what differed. Do not simply run it again until it passes.
2. **Find what limits it.** Drawing in React, layout, painting, calculation, memory being cleaned up, or waiting for the network? Each shows differently in the recording. "It felt slow" and "this loop looks slow" are guesses.
3. **Name the cause,** and test it: remove that one thing and measure again. If the time does not change, the cause was wrong.
4. **Fix it where it starts.** Usually that means doing less: telling fewer components, drawing fewer rows, or not working something out twice.
5. **Prove it** with the measurement from step 1, and with the correctness checks.
6. **Keep the case,** so that it cannot come back.

### What does not count as a fix

| Shortcut | Why not | Stopped by |
| --- | --- | --- |
| Raising the limit, or running the check again until it passes | The slowness stays | The protected list. A second try counts as a fault |
| A timer that delays the work | It moves the delay and adds a new order of events | `use-lifetime` |
| Keeping results in a hidden list | It goes stale, which is the most common mistake in [Univer's history](research/repeated-mistakes.md) | `no-shared-state`. Anything kept is registered, and compared with a fresh calculation |
| `memo` here and there | It hides that a component is told too much | `no-hand-memo` |
| Skipping the copy for screen readers, or a blurred picture while scrolling | Faster by doing less of the job | The three answers must agree |
| A special case for the file in the test | It is slow for everyone else | The check also runs on files that the agent does not see |

## What is not proven

- **Real content.** The test cells had numbers and plain text. Styles, conditional formats and charts cost more. Unit 1.6 measures them.
- **Other computers.** It ran on one Mac with one browser. Chrome's own report of shown and dropped frames covers the graphics part, but only for this Mac.
- **Typing in Chinese or Japanese,** touch, and other browsers. The small editor does not have a real text field yet. Unit 1.7 builds and tests it.
- **React Compiler and the Oxlint rules** on our code.
- **The small editor is not the product.** It shows that the approach works, and that the checks notice mistakes.
