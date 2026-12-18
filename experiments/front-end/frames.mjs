// node experiments/front-end/frames.mjs
// Does it reach 60 frames a second? Counted on pictures that were finished, over the whole time, and compared with what Chrome says it showed.
import { withChrome } from './chrome.mjs'
const beat = 1000 / 60
let problems = 0; const must = (ok) => { if (!ok) { problems++; console.log('    PROBLEM') } }
/** How many beats of the screen passed without a new picture. The whole time counts, because many gaps that are each a little too long are also too slow. */
export const missed = (times) => times.length < 2 ? undefined : Math.max(0, Math.round((times.at(-1) - times[0]) / beat) - (times.length - 1))
const every = (gaps) => gaps.reduce((list, g) => [...list, list.at(-1) + g], [0])
console.log('The counting itself, on recordings that we know')
for (const [name, gaps, right] of [['300 pictures, each on time', Array(299).fill(beat), 0], ['50 pictures a second, all evenly late', Array(299).fill(20), 60], ['three pictures left out', [...Array(296).fill(beat), ...Array(3).fill(2 * beat)], 3], ['one picture left out', [...Array(298).fill(beat), 2 * beat], 1]]) { const n = missed(every(gaps)); console.log(`  ${name}: ${n} missed`); must(n === right) }
must(missed([]) === undefined && missed([1]) === undefined)

const lazy = (code, name) => { if (name !== 'view.ts') return code; const a = 'this.screen.paint(this.#canvas, this);'; if (!code.includes(a)) throw new Error('Nothing to change'); return code.replace(a, 'if ((globalThis.n_ = (globalThis.n_ ?? 0) + 1) % 40) this.screen.paint(this.#canvas, this);') }
await withChrome({ ours: undefined, lazy }, async (open) => {
  const page = await open('ours'), busy = async (p) => (await p.metrics()).TaskDuration * 1000, at = (list, q) => [...list].sort((a, b) => a - b)[Math.floor((list.length - 1) * q)] ?? 0
  const run = async (kind, slower, frames = 300, p = page) => {
    await p.send('Page.bringToFront'); await p.send('Emulation.setCPUThrottlingRate', { rate: 1 }); const before = missed((await p.run('empty(60)')).times)
    await p.send('Emulation.setCPUThrottlingRate', { rate: slower }); const spent = await busy(p)
    const { value: { times, asked, pictures, work, long }, shown, dropped } = await p.presented(() => p.run(`scroll_(${JSON.stringify(kind)}, ${frames})`)), used = (await busy(p)) - spent
    await p.send('Emulation.setCPUThrottlingRate', { rate: 1 }); const after = missed((await p.run('empty(60)')).times)
    // Every place we scrolled to must have its picture, in order. Without one, the time between two pictures says nothing.
    let next = 0; for (const x of pictures) if (x.top === asked[next]) next++
    const drawn = kind === 'elements' ? undefined : asked.length > 0 && next === asked.length
    return { frames, finished: drawn === undefined ? frames : pictures.length, missed: missed(drawn === undefined || kind === 'pauses' ? times : pictures.map((x) => x.time)), drawn, shown, dropped, long: long.length, worst: Math.round(Math.max(...times.slice(1).map((t, i) => t - times[i]))), draw: at(work, 0.95), slowest: Math.max(0, ...work), busy: used / frames, calm: before === 0 && after === 0 }
  }
  const show = (name, r) => { console.log(`  ${name.padEnd(52)} ${String(r.missed).padStart(3)} of ${r.frames} missed, ${r.drawn === undefined ? '' : r.drawn ? 'every picture finished, ' : 'PICTURES MISSING, '}Chrome showed ${r.shown} and dropped ${r.dropped}, worst wait ${r.worst} ms, our work ${r.draw.toFixed(1)} ms, at most ${r.slowest.toFixed(1)}, page busy ${r.busy.toFixed(1)} ms a frame${r.calm ? '' : '. THE COMPUTER WAS BUSY'}`); return r }
  /** An empty page that misses a frame means that the computer was busy, and fewer pictures in Chrome's own record than we finished mean that the record is not complete. Then this says nothing about us, and it is not a pass. */
  const clear = (r) => r.calm && r.shown >= r.finished * 0.95, good = (r) => clear(r) && r.missed === 0 && r.drawn !== false && r.dropped === 0 && r.long === 0
  const decide = (name, r) => { show(name, r); if (!clear(r)) console.log('    NOT DECIDED: run it again when nothing else is running'); must(good(r)) }
  await run('ours', 1, 60); await run('elements', 1, 60)
  const steady = async (rate) => { await page.send('Emulation.setCPUThrottlingRate', { rate }); return page.run('steady()') }
  for (const rate of [1, 4, 6]) { const s = await steady(rate); console.log(`${rate === 1 ? '\n' : ''}Asked for ${rate} times slower: drawing once takes ${s.paint.toFixed(2)} ms, a fixed sum takes ${s.maths.toFixed(0)} ms`) }
  must(!good({ calm: true, frames: 300, finished: 300, shown: 0, missed: 0, drawn: true, dropped: 0, long: 0 }))
  console.log('Scrolling 100,000 rows, 840 cells on a screen of 1,600 by 900, at double sharpness')
  decide('One canvas, and React only around it', await run('ours', 1))
  decide('The same, on a computer four times slower', await run('ours', 4))
  show('The same, six times slower', await run('ours', 6))
  show('Every cell is a React element', await run('elements', 1)); show('The same, four times slower', await run('elements', 4))
  console.log('Scrolling, resting, typing, and 200 cells changed by others every 7 frames')
  decide('Our way', await run('pauses', 1)); decide('The same, four times slower', await run('pauses', 4))
  console.log('While an 80 ms calculation runs twice a second')
  const here = show('Calculating in the page', await run('calculate here', 1)); must(here.missed > 20 && here.long > 0)
  decide('Calculating beside it, in a worker', await run('calculate beside', 1))
  console.log('Mistakes made on purpose')
  must(!good(show('The text of every cell is measured in every frame', await run('slow', 4))))
  const other = await open('lazy'); await run('ours', 1, 60, other); must(!good(show('One picture in 40 is left out', await run('ours', 1, 300, other)))); must(!good(show('The same, while resting and typing', await run('pauses', 1, 300, other))))
})
console.log(`\n${problems} problems`); process.exit(problems ? 1 : 0)
