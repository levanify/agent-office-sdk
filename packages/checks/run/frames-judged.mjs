import { cpus, loadavg } from 'node:os'
import { afterTheStart, missedFrames, verdictOn } from '../src/sheet-editor/shown-frames.ts'
import { shownWhile } from './shown-by-chrome.mjs'

export const busy = () => loadavg()[0] > cpus().length / 2
export const load = () => `load ${loadavg()[0].toFixed(0)} on ${cpus().length} cores`
const slowedBy = async (page, rate) => (await page.context().newCDPSession(page)).send('Emulation.setCPUThrottlingRate', { rate })

export const gapsInSteps = (page, each, given, count = 300) => page.evaluate(async ([source, with_, steps]) => {
  const step = new Function(`return ${source}`)(), took = [], frame = () => new Promise((go) => requestAnimationFrame(go))
  for (let i = 0; i < 20; i++) await frame()
  let last = performance.now()
  for (let i = 0; i < steps; i++) { step(i, with_); await frame(); const now = performance.now(); took.push(now - last); last = now }
  return took
}, [each.toString(), given, count])

export async function gapsDuring(page, work) {
  await page.evaluate(() => {
    const gaps = []
    let last, on = true
    const frame = () => { const now = performance.now(); if (last !== undefined) gaps.push(now - last); last = now; if (on) requestAnimationFrame(frame) }
    requestAnimationFrame(frame)
    globalThis.gapsUntilNow = () => { on = false; return gaps }
  })
  await work()
  return page.evaluate(() => globalThis.gapsUntilNow())
}

export async function framesJudged(page, go, { allowed = 0, slower = 1, begin = async () => undefined, changes, startWithin } = {}) {
  const blank = await page.context().newPage(), tries = []
  const quiet = async () => { await blank.bringToFront(); await slowedBy(blank, slower); const gaps = await gapsInSteps(blank, () => undefined, null); await page.bringToFront(); return missedFrames(gaps) === 0 }
  try {
    for (let n = 0; n < 4 && (tries.at(-1)?.verdict ?? 'not decided') === 'not decided'; n++) {
      await slowedBy(page, slower)
      await begin()
      const before = await quiet(), { value, shown, dropped } = await shownWhile(page, go), after = await quiet(), { firstPicture, startedLate, gaps } = afterTheStart(value, startWithin), missed = missedFrames(gaps), made = changes === undefined ? gaps.length : Math.max(changes, shown + dropped)
      tries.push({ verdict: verdictOn({ made, shown, missed, allowed, calm: before && after && !busy(), startedLate }), says: `${startWithin === undefined ? '' : `the first picture after a pause within ${startWithin} ms: ${firstPicture.toFixed(0)} ms, then `}${missed} of ${gaps.length} pictures missed${allowed === 0 ? '' : ` where ${allowed} are allowed`}, Chrome says that it showed ${shown}${changes === undefined ? '' : ` and dropped ${dropped}`}, the longest took ${Math.max(...gaps).toFixed(0)} ms` })
    }
  } finally { await blank.close(); await slowedBy(page, 1) }
  return tries.at(-1)
}
