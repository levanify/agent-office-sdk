// node experiments/front-end/performance.mjs
// What a check can notice by itself, with the same tools a person has in Chrome. Each measurement has a limit, and a wrong version that must break it.
import { gzipSync } from 'node:zlib'
import { bundle, withChrome } from './chrome.mjs'
let problems = 0; const test = (ok, text) => { if (!ok) problems++; console.log(`  ${ok ? 'passes ' : 'PROBLEM'}  ${text}`) }
const swap = (where, a, b) => (code, name) => { if (name !== where) return code; if (!code.includes(a)) throw new Error(`Nothing to change: ${a}`); return code.replace(a, b) }
const versions = {
  ours: undefined, same: undefined,
  'keeps every canvas': swap('view.ts', 'const size = new ResizeObserver(', '(globalThis.kept ??= []).push(canvas); const size = new ResizeObserver('),
  'draws all the time': swap('view.ts', 'this.screen.paint(this.#canvas, this);', 'this.screen.paint(this.#canvas, this); this.#ask(true);'),
  'measures the page while changing it': swap('grid.tsx', 'const press = (event) =>', 'const press = (event) => { const cells = document.querySelectorAll("td"); for (let i = 0; i < 40; i++) { cells[i].style.width = `${80 + i % 2 + cells[i].offsetWidth % 2}px` } return press_(event) }; const press_ = (event) =>'),
  'works for 120 ms on each key': swap('grid.tsx', 'const press = (event) =>', 'const press = (event) => { const until = performance.now() + 120; while (performance.now() < until); return press_(event) }; const press_ = (event) =>'),
  'measures the page on one letter in ten': swap('grid.tsx', 'const press = (event) =>', 'const press = (event) => { if ((globalThis.k_ = (globalThis.k_ ?? 0) + 1) % 10 === 0) { const cells = document.querySelectorAll("td"); for (let i = 0; i < 12; i++) { cells[i].style.width = `${80 + i % 2 + cells[i].offsetWidth % 2}px` } } return press_(event) }; const press_ = (event) =>'),
  'each cell for screen readers does a little more': swap('grid.tsx', 'function ReaderCell({ view, id }) {', 'function ReaderCell({ view, id }) { let x = 1; for (let i = 0; i < 1500; i++) x = Math.sqrt(x + i); globalThis.x_ = x;'),
  'draws 15 of 100 rows twice': swap('page', "g.strokeStyle = '#d9d9d9'; g.lineWidth = 1;", "drawAgain(g, f, first, shift); g.strokeStyle = '#d9d9d9'; g.lineWidth = 1;"),
}
const drawAgain = "const drawAgain = (g, f, first, shift) => { for (let c = 0; c < columns; c++) { g.textAlign = c ? 'right' : 'left'; const x = c ? (c + 1) * wide - 6 : 6; for (let r = 0; r < shown * 0.15; r++) g.fillText(f.cell(`${c}:${first + r}`), x, r * high - shift + high / 2) } }\n"
const twice = versions['draws 15 of 100 rows twice']; versions['draws 15 of 100 rows twice'] = (code, name) => name === 'page' ? twice(code, name).replace('  const paint = (canvas, view) => {', `  ${drawAgain}  const paint = (canvas, view) => {`) : code

const pause = (ms) => new Promise((go) => setTimeout(go, ms))
/** Memory after closing files, once everything that can be thrown away has been. */
async function left(page) { const look = async () => { for (let i = 0; i < 3; i++) await page.send('HeapProfiler.collectGarbage'); const { nodes, jsEventListeners } = await page.send('Memory.getDOMCounters'); return { nodes, listeners: jsEventListeners, kb: Math.round((await page.metrics()).JSHeapUsedSize / 1024) } }
  await page.run('openAndClose(5)'); const a = await look(); await page.run('openAndClose(40)'); const b = await look(); return { nodes: b.nodes - a.nodes, listeners: b.listeners - a.listeners, kb: b.kb - a.kb } }
/** Each letter is measured on its own. An average would hide one slow letter between nineteen quick ones. */
async function typing(page) { await page.run('show()'); await pause(500); const layouts = [], count = async () => (await page.metrics()).LayoutCount
  for (let i = 0; i < 20; i++) { const before = await count(); for (const type of ['keyDown', 'keyUp']) await page.send('Input.dispatchKeyEvent', { type, key: '7', code: 'Digit7', text: type === 'keyDown' ? '7' : undefined }); await pause(60); layouts.push(await count() - before) }
  const waits = await page.run('waits'); return { layouts: Math.max(...layouts), measured: waits.length, worst: waits.length === 20 ? Math.round(Math.max(...waits)) : undefined, letters: (await page.run('said()')).length } }
async function idle(page) { await page.run('show()'); await pause(800); const before = await page.metrics(); await pause(1500); const after = await page.metrics(); return (after.TaskDuration - before.TaskDuration) * 1000 / 1.5 }
/** Both versions take turns on the same computer, so a busy moment hits both. */
async function compare(a, b, what, rounds = 14) { const took = [[], []]; await a.run(what); await b.run(what)
  for (let i = 0; i < rounds; i++) for (const k of i % 2 ? [1, 0] : [0, 1]) took[k].push(await [a, b][k].run(what))
  const half = (l) => [...l].sort((x, y) => x - y)[l.length >> 1], [old, now] = took; let wins = 0; for (const x of old) for (const y of now) wins += y > x ? 1 : y === x ? 0.5 : 0
  const z = (wins - rounds * rounds / 2) / Math.sqrt(rounds * rounds * (2 * rounds + 1) / 12); return { slower: half(now) / half(old) - 1, sure: z > 3, worse: z > 3 && half(now) / half(old) > 1.05 } }
/** Where the time went, by the name of our function. What the browser does for it, such as drawing text, counts for the function that asked. */
async function profile(page, what) { await page.send('Profiler.enable'); await page.send('Profiler.setSamplingInterval', { interval: 200 }); await page.send('Profiler.start'); await page.run(what); const { profile: p } = await page.send('Profiler.stop')
  const own = {}, name = new Map(), walk = (n, above) => { const ours = n.callFrame.url ? n.callFrame.functionName || '(no name)' : above; name.set(n.id, ours); for (const c of n.children ?? []) walk(byId.get(c), ours) }, byId = new Map(p.nodes.map((n) => [n.id, n])); walk(p.nodes[0], '(browser)'); p.samples.forEach((id, i) => { own[name.get(id)] = (own[name.get(id)] ?? 0) + p.timeDeltas[i] / 1000 }); return own }

const size = gzipSync(bundle()).length
await withChrome(versions, async (open) => {
  const pages = Object.fromEntries(await Promise.all(Object.keys(versions).map(async (v) => [v, await open(v)]))), front = (p) => p.send('Page.bringToFront'), on = async (v, go) => { await front(pages[v]); return go(pages[v]) }
  console.log('Memory: 40 files opened and closed'); const fine = (m) => m.nodes <= 5 && m.listeners <= 0 && m.kb < 200, say = (m) => `${m.nodes} elements, ${m.listeners} listeners and ${m.kb} KB stayed`
  const m1 = await on('ours', left), m2 = await on('keeps every canvas', left); test(fine(m1), `ours: ${say(m1)}`); test(!fine(m2), `"keeps every canvas" is noticed: ${say(m2)}`)
  console.log('Nobody touches anything'); const i1 = await on('ours', idle), i2 = await on('draws all the time', idle); test(i1 < 5, `ours: ${i1.toFixed(1)} ms of work a second`); test(i2 > 20, `"draws all the time" is noticed: ${i2.toFixed(0)} ms`)
  console.log('Typing 20 letters, with real key presses'); const t1 = await on('ours', typing), t2 = await on('measures the page while changing it', typing), t3 = await on('works for 120 ms on each key', typing)
  // Twenty letters must give twenty times. A letter without a time is not a quick letter: then nothing is decided, and that is not a pass.
  const quick = (t) => t.letters === 20 && t.measured === 20 && t.layouts <= 2 && t.worst <= 50
  test(quick(t1), `ours: at most ${t1.layouts} layouts for a letter, and the slowest of ${t1.measured} was on the screen in ${t1.worst} ms`)
  test(t2.layouts > 2, `"measures the page while changing it" is noticed: ${t2.layouts} layouts for a letter`); test(t3.worst > 100, `"works for 120 ms on each key" is noticed: ${t3.worst} ms`)
  const t4 = await on('measures the page on one letter in ten', typing); test(t4.layouts > 2, `"measures the page on one letter in ten" is noticed, because no average is taken: ${t4.layouts} layouts for the worst letter`)
  const twins = [['Drawing the picture', 'paints(10)', 'draws 15 of 100 rows twice', 'drawAgain'], ['Scrolling, resting, choosing, typing and changes by others, in the whole editor', 'rounds(12)', 'each cell for screen readers does a little more', 'ReaderCell']]
  console.log('Compared with the version before it, taking turns on the same computer')
  for (const [name, what, worse, culprit] of twins) {
    console.log(` ${name}`); const none = []; for (let k = 0; k < 8; k++) none.push(await compare(pages.ours, pages.same, what)); test(none.every((r) => !r.worse), `The same code against itself, 8 times: no false alarm. The largest difference was ${(Math.max(...none.map((r) => Math.abs(r.slower))) * 100).toFixed(1)}%`)
    const slow = []; for (let k = 0; k < 4; k++) slow.push(await compare(pages.ours, pages[worse], what)); test(slow.every((r) => r.worse), `"${worse}" is noticed, 4 times of 4: ${slow.map((r) => `${(r.slower * 100).toFixed(0)}%`).join(', ')} slower`)
    const [a, b] = [await profile(pages.ours, what), await profile(pages[worse], what)], grew = Object.keys(b).filter((n) => !n.startsWith('(')).map((n) => [n, b[n] - (a[n] ?? 0)]).sort((x, y) => y[1] - x[1])
    test(grew[0][0] === culprit, `The report names the cause. What grew most: ${grew.slice(0, 3).map(([n, ms]) => `${n} +${ms.toFixed(0)} ms`).join(', ')}`)
  }
})
console.log(`\nThe page is ${(size / 1024).toFixed(0)} KB to download, nearly all of it React`)
console.log(`${problems} problems`); process.exit(problems ? 1 : 0)
