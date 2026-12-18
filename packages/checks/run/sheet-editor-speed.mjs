import { spawn } from 'node:child_process'
import { mkdtemp, rm } from 'node:fs/promises'
import { cpus, loadavg, tmpdir } from 'node:os'
import { join } from 'node:path'
import { missedFrames, verdictOn } from '../src/sheet-editor/shown-frames.ts'
import { servePage } from './sheet-editor-page.mjs'
import { shownWhile } from './shown-by-chrome.mjs'

// node packages/checks/run/sheet-editor-speed.mjs scroll|rest|slower
// It ends with 2 when the computer was too busy to decide, which is not a pass.
const asked = process.argv[2], pause = (ms) => new Promise((go) => setTimeout(go, ms)), half = (list) => [...list].sort((a, b) => a - b)[list.length >> 1]
let problems = 0, undecided = false
const test = (ok, text) => { if (!ok) problems++; console.log(`  ${ok ? 'passes ' : 'PROBLEM'}  ${text}`) }
const unsure = (text) => { undecided = true; console.log(`  not decided  ${text}`) }

const busy = () => loadavg()[0] > cpus().length / 2
const judged = (ok, text) => { if (ok || !busy()) test(ok, text); else unsure(`${text}. The computer was busy with something else (load ${loadavg()[0].toFixed(0)} on ${cpus().length} cores)`) }
const gapsWhile = (page, each) => page.evaluate(async (source) => {
  const step = new Function(`return ${source}`)(), took = [], frame = () => new Promise((go) => requestAnimationFrame(go))
  for (let i = 0; i < 20; i++) await frame()
  let last = performance.now()
  for (let i = 0; i < 300; i++) { step(i); await frame(); const now = performance.now(); took.push(now - last); last = now }
  return took
}, each.toString())
async function scroll() {
  console.log('Scrolling 100,000 cells with formats, colour scales, bars and 12 charts')
  const served = await servePage()
  try {
    const { page } = await served.open('busy', { width: 1440, height: 900 }), blank = await page.context().newPage(), nothing = async (slower) => { await blank.bringToFront(); await (await blank.context().newCDPSession(blank)).send('Emulation.setCPUThrottlingRate', { rate: slower }); const gaps = await gapsWhile(blank, () => undefined); await page.bringToFront(); return missedFrames(gaps) }
    await blank.goto(served.address)
    const changes = 50, ways = { 'up and down': (i) => { document.querySelector('.ao-grid-scroll').scrollTop += 137 + i % 3 }, 'while another person changes a cell in view ten times a second': (i) => { document.querySelector('.ao-grid-scroll').scrollTop += 137; if (i % 6 === 0) globalThis.host.other([{ edit: 'setCells', at: `Sheet1!B${Math.round(document.querySelector('.ao-grid-scroll').scrollTop / 20) + 12}`, values: [[i]] }]) } }
    for (const slower of [1, 4]) for (const [name, way] of Object.entries(ways)) {
      const most = slower === 4 && name !== 'up and down' ? 3 * changes : 0, tries = []
      for (let n = 0; n < 4; n++) {
        await (await page.context().newCDPSession(page)).send('Emulation.setCPUThrottlingRate', { rate: slower })
        await page.evaluate(() => { document.querySelector('.ao-grid-scroll').scrollTop = 0 }); await pause(500)
        const before = await nothing(slower), { value: gaps, shown } = await shownWhile(page, () => gapsWhile(page, way)), after = await nothing(slower)
        const missed = missedFrames(gaps)
        tries.push({ verdict: verdictOn({ made: gaps.length, shown, missed, allowed: most, calm: before + after === 0 && !busy() }), missed, shown, longest: Math.max(...gaps) })
        if (tries.at(-1).verdict !== 'not decided') break
      }
      const last = tries.at(-1), says = `${name}, with ${slower === 1 ? 'the whole processor' : 'a quarter of the processor'}: ${last.missed} of 300 pictures missed, Chrome says that it showed ${last.shown}${most === 0 ? '' : `, where three for each change are allowed`}, the longest took ${last.longest.toFixed(0)} ms`
      if (last.verdict === 'not decided') unsure(`${says}. The computer was busy with something else (load ${loadavg()[0].toFixed(0)} on ${cpus().length} cores)`); else test(last.verdict === 'good', says)
    }
  } finally { await served.close() }
}

async function rest() {
  console.log('Nobody touches anything')
  const served = await servePage(), folder = await mkdtemp(join(tmpdir(), 'sheet-rest-')), program = process.platform === 'darwin' ? '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome' : 'google-chrome'
  const chrome = spawn(program, ['--headless=new', `--user-data-dir=${folder}`, '--remote-debugging-port=0', '--no-first-run', '--window-size=1280,800', 'about:blank'], { stdio: ['ignore', 'ignore', 'pipe'] }), sockets = []
  try {
    const place = await new Promise((go, not) => { let said = ''; chrome.once('error', not); chrome.stderr.on('data', (part) => { said += part; const found = /ws:\/\/([^/\s]+)/.exec(said); if (found !== null) go(`http://${found[1]}`) }) })
    const tab = async (address) => {
      const made = await (await fetch(`${place}/json/new?${address}`, { method: 'PUT' })).json(), socket = new WebSocket(made.webSocketDebuggerUrl), waiting = new Map(); let count = 0
      sockets.push(socket); await new Promise((go) => { socket.onopen = go }); socket.onmessage = ({ data }) => { const said = JSON.parse(data); waiting.get(said.id)?.(said.result) }
      const send = (method, params = {}) => new Promise((go) => { const id = ++count; waiting.set(id, go); socket.send(JSON.stringify({ id, method, params })) })
      const run = async (expression) => { const { result, exceptionDetails } = await send('Runtime.evaluate', { expression, awaitPromise: true, returnByValue: true }); if (exceptionDetails !== undefined) throw new Error(exceptionDetails.exception?.description ?? exceptionDetails.text); return result.value }
      return { send, run, front: async () => { await fetch(`${place}/json/activate/${made.id}`); await pause(400) } }
    }
    const page = await tab(served.address), other = await tab('about:blank'); await page.front(); await page.send('Performance.enable')
    for (let i = 0; i < 100 && await page.run('globalThis.ready') !== true; i++) await pause(100)
    await page.run("open('small')"); await pause(1_000)
    await page.run('{ globalThis.drawn = 0; const pen = CanvasRenderingContext2D.prototype, { fillRect } = pen; pen.fillRect = function (...box) { globalThis.drawn++; return fillRect.apply(this, box) } }')
    const work = async () => { const now = async () => (await page.send('Performance.getMetrics')).metrics.find((m) => m.name === 'TaskDuration').value, before = await now(), drawn = await page.run('globalThis.drawn'); await pause(4_000); return { ms: (await now() - before) * 250, drawn: await page.run('globalThis.drawn') - drawn } }
    const press = async (x, y) => { for (const type of ['mousePressed', 'mouseReleased']) await page.send('Input.dispatchMouseEvent', { type, x, y, button: 'left', clickCount: 1 }) }, says = ({ ms, drawn }) => `${ms.toFixed(1)} ms of work in a second, ${drawn} things drawn`
    await press(500, 400); await pause(600); const chosen = await work(); test(chosen.ms < 5 && chosen.drawn === 0, `A chosen cell: ${says(chosen)}`)
    await page.run(`globalThis.host.others([{ id: 'u_ben', name: 'Ben', colour: '#b45309', connection: 'c_2', place: globalThis.host.lastHere }])`); await pause(3_600); const company = await work(); test(company.ms < 5 && company.drawn === 0, `Somebody else is here and does nothing: ${says(company)}`)
    await page.send('Input.insertText', { text: '7' }); await pause(600); const caret = await work(); test(await page.run("document.activeElement.value") === '7' && caret.ms < 5 && caret.drawn === 0, `A caret that blinks in a cell: ${says(caret)}`)
    for (const type of ['keyDown', 'keyUp']) await page.send('Input.dispatchKeyEvent', { type, key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 })
    await other.front(); test(await page.run('document.visibilityState') === 'hidden', 'The tab is really hidden behind another one'); const hidden = await work(); test(hidden.ms < 5 && hidden.drawn === 0, `A hidden tab: ${says(hidden)}`)
    const before = await page.run('globalThis.drawn'); for (let i = 0; i < 40; i++) { await page.run(`{ globalThis.host.other([{ edit: 'setCells', at: 'Model!C5', values: [[${500 + i}]] }]) }`); await pause(20) }; await pause(500)
    test(await page.run('globalThis.drawn') === before, 'Forty changes by another person while it is hidden draw nothing'); await page.front(); await pause(500); const seen = await page.run("[...document.querySelectorAll('[role=gridcell]')].find((c) => /-r5c3$/.test(c.id))?.textContent.trim()"); test(seen === '539.0' && await page.run('globalThis.drawn') > before, `Back in front, the last of them is on the screen: ${seen}`)
  } finally { for (const socket of sockets) socket.close(); const ended = new Promise((go) => { chrome.once('exit', go) }); chrome.kill(); await ended; await served.close(); await rm(folder, { recursive: true, force: true, maxRetries: 5, retryDelay: 200 }) }
}

const things = { small: 'A small model', large: '100,000 cells', busy: '100,000 cells with rules and charts' }
const versions = {
  ours: undefined, same: undefined,
  everywhere: { file: 'grid-paint.ts', from: 'paintHeads(context, view, panes)', to: 'paintHeads(context, view, panes)\n    drawnAgain(() => { for (const pane of panes.list) within(context, pane.frame, () => { paintChoice(context, view, panes, pane) }) })', end: 'function drawnAgain(once) { const until = performance.now() + 0.9; while (performance.now() < until) once() }' },
  charts: { file: 'layout/chart-pictures.ts', from: 'const made = this.#make(drawing, frame)', to: 'chartTwice(() => this.#make(drawing, frame))\n    const made = this.#make(drawing, frame)', end: 'function chartTwice(make) { make(); make() }' },
}
async function slower() {
  console.log('The same work in two versions, in turns')
  const all = await Promise.all(Object.entries(versions).map(async ([name, mistake]) => [name, await servePage(mistake, 'sheet', { readable: true })]))
  try {
    const pages = {}
    for (const [name, served] of all) { pages[name] = {}; for (const what of Object.keys(things)) { const { page } = await served.open(what, { width: 1440, height: 900, sharp: 1 }), cdp = await page.context().newCDPSession(page); await cdp.send('Performance.enable'); pages[name][what] = { page, cdp } } }
    const go = async ({ page, cdp }) => {
      const now = async () => (await cdp.send('Performance.getMetrics')).metrics.find((m) => m.name === 'TaskDuration').value, before = await now()
      await page.evaluate(async () => { const el = document.querySelector('.ao-grid-scroll'), { name } = globalThis.host.view().reader.sheets[0], frame = () => new Promise((then) => requestAnimationFrame(then)); for (let i = 0; i < 24; i++) { el.scrollTop = (i % 12) * 60; if (i % 4 === 0) globalThis.host.other([{ edit: 'setCells', at: `${name}!D6`, values: [[i + Math.random()]] }]); await frame() } })
      return (await now() - before) * 1_000
    }
    async function compare(a, b, rounds = 24) {
      const took = [[], []]; await go(a); await go(b)
      for (let i = 0; i < rounds; i++) for (const k of i % 2 === 0 ? [0, 1] : [1, 0]) took[k].push(await go([a, b][k]))
      const [old, now] = took; let wins = 0; for (const x of old) for (const y of now) wins += y > x ? 1 : y === x ? 0.5 : 0
      const z = (wins - rounds * rounds / 2) / Math.sqrt(rounds * rounds * (2 * rounds + 1) / 12), more = half(now) / half(old) - 1
      return { more, worse: z > 3 && more > 0.05 }
    }
    async function profile(one) {
      await one.cdp.send('Profiler.enable'); await one.cdp.send('Profiler.setSamplingInterval', { interval: 200 }); await one.cdp.send('Profiler.start'); for (let i = 0; i < 3; i++) await go(one)
      const { profile: made } = await one.cdp.send('Profiler.stop'), byId = new Map(made.nodes.map((n) => [n.id, n])), under = new Map(), total = {}
      const walk = (n, above) => { const names = n.callFrame.url === '' ? above : new Set([...above, n.callFrame.functionName || '(no name)']); under.set(n.id, names); for (const c of n.children ?? []) walk(byId.get(c), names) }
      walk(made.nodes[0], new Set()); made.samples.forEach((id, i) => { for (const name of under.get(id)) total[name] = (total[name] ?? 0) + made.timeDeltas[i] / 1_000 })
      return total
    }
    const percent = (n) => `${n >= 0 ? '+' : ''}${(n * 100).toFixed(0)}%`, against = async (name) => { const found = {}; for (const what of Object.keys(things)) found[what] = await compare(pages.ours[what], pages[name][what]); return found }, said = (found) => Object.entries(found).map(([what, { more }]) => `${things[what]} ${percent(more)}`).join(', ')
    const grew = async (name, what) => { const a = await profile(pages.ours[what]), b = await profile(pages[name][what]); return Object.entries(b).filter(([n]) => a[n] === undefined || b[n] > a[n] * 1.3).map(([n, ms]) => [n, ms - (a[n] ?? 0)]).sort((x, y) => y[1] - x[1]).slice(0, 8) }
    const again = await against('same'); judged(Object.values(again).every((r) => !r.worse), `The same version against itself is not called slower: ${said(again)}`)
    const every = await against('everywhere'); judged(Object.values(every).every((r) => r.worse), `A picture that takes a little longer is noticed in every kind of file: ${said(every)}`)
    const cause = await grew('everywhere', 'large'); test(cause.some(([name]) => name === 'drawnAgain'), `What grew most: ${cause.map(([name, ms]) => `${name} +${ms.toFixed(0)} ms`).join(', ')}`)
    const only = await against('charts'); judged(only.busy.worse && !only.small.worse && !only.large.worse, `A chart that is made three times is noticed, and only in the file with charts: ${said(only)}`)
    const chart = await grew('charts', 'busy'); test(chart.some(([name]) => name === 'chartTwice'), `What grew most: ${chart.map(([name, ms]) => `${name} +${ms.toFixed(0)} ms`).join(', ')}`)
  } finally { for (const [, served] of all) await served.close() }
}
const groups = { scroll, rest, slower }
for (const [name, go] of Object.entries(groups)) if (asked === undefined || asked === name) await go()
console.log(`${problems} problems${undecided ? ', and something was not decided because the computer was busy' : ''}`)
process.exitCode = problems > 0 ? 1 : undecided ? 2 : 0
