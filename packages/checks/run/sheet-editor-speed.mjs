import { execFileSync, spawn } from 'node:child_process'
import { mkdtemp, readdir, realpath, rm, stat, symlink } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { busy, framesJudged, gapsInSteps, load } from './frames-judged.mjs'
import { servePage } from './sheet-editor-page.mjs'

// bun --no-env-file --no-install packages/checks/run/sheet-editor-speed.mjs scroll|rest|letters|opening|slower
// It ends with 2 when the computer was too busy to decide, which is not a pass.
const asked = process.argv[2], pause = (ms) => new Promise((go) => setTimeout(go, ms)), half = (list) => [...list].sort((a, b) => a - b)[list.length >> 1]
let problems = 0, undecided = false
const test = (ok, text) => { if (!ok) problems++; const log = ok ? console.log : console.error; log(`  ${ok ? 'passes ' : 'PROBLEM'}  ${text}`) }
const unsure = (text) => { undecided = true; console.log(`  not decided  ${text}`) }

const judged = (ok, text) => { if (ok || !busy()) test(ok, text); else unsure(`${text}. The computer was busy with something else (${load()})`) }
async function scroll() {
  console.log('Scrolling 100,000 cells with formats, colour scales, bars and 12 charts')
  const served = await servePage()
  try {
    const { page } = await served.open('busy', { width: 1440, height: 900 })
    const ways = { 'up and down': (i) => { document.querySelector('.ao-grid-scroll').scrollTop += 137 + i % 3 }, 'while another person changes a cell in view ten times a second': (i) => { document.querySelector('.ao-grid-scroll').scrollTop += 137; if (i % 6 === 0) globalThis.host.other([{ edit: 'setCells', at: `Sheet1!B${Math.round(document.querySelector('.ao-grid-scroll').scrollTop / 20) + 12}`, values: [[i]] }]) } }
    for (const slower of [1, 4]) for (const [name, way] of Object.entries(ways)) {
      const allowed = slower === 4 && name !== 'up and down' ? 30 : 0, begin = async () => { await page.evaluate(() => { document.querySelector('.ao-grid-scroll').scrollTop = 0 }); await pause(500) }
      const { verdict, says } = await framesJudged(page, () => gapsInSteps(page, way), { allowed, slower, begin, startWithin: slower === 1 ? 50 : 100 }), all = `${name}, with ${slower === 1 ? 'the whole processor' : 'a quarter of the processor'}: ${says}`
      if (verdict === 'not decided') unsure(`${all}. The computer was busy with something else (${load()})`); else test(verdict === 'good', all)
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
    await page.run("openFixture('small')"); await pause(1_000)
    await page.run('{ globalThis.drawn = 0; const pen = CanvasRenderingContext2D.prototype, { fillRect } = pen; pen.fillRect = function (...box) { globalThis.drawn++; return fillRect.apply(this, box) } }')
    const work = async () => { const now = async () => (await page.send('Performance.getMetrics')).metrics.find((m) => m.name === 'TaskDuration').value, before = await now(), drawn = await page.run('globalThis.drawn'); await pause(4_000); return { ms: (await now() - before) * 250, drawn: await page.run('globalThis.drawn') - drawn } }
    const says = ({ ms, drawn }) => `${ms.toFixed(1)} ms of work in a second, ${drawn} things drawn`
    await page.run(`document.querySelector('input[aria-label="Go to a cell or a name"]').focus()`)
    await page.send('Input.insertText', { text: 'E13' })
    for (const type of ['keyDown', 'keyUp']) await page.send('Input.dispatchKeyEvent', { type, key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13 })
    await pause(600); const chosen = await work(); test(await page.run("document.activeElement.getAttribute('aria-label')") === 'Cell E13' && chosen.ms < 5 && chosen.drawn === 0, `A chosen cell: ${says(chosen)}`)
    await page.run(`globalThis.host.others([{ id: 'u_ben', name: 'Ben', colour: '#b45309', connection: 'c_2', place: globalThis.host.lastHere }])`); await pause(3_600); const company = await work(); test(company.ms < 5 && company.drawn === 0, `Somebody else is here and does nothing: ${says(company)}`)
    await page.send('Input.insertText', { text: '7' }); await pause(600); const caret = await work(); test(await page.run("document.activeElement.value") === '7' && caret.ms < 5 && caret.drawn === 0, `A caret that blinks in a cell: ${says(caret)}`)
    for (const type of ['keyDown', 'keyUp']) await page.send('Input.dispatchKeyEvent', { type, key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 })
    await other.front(); test(await page.run('document.visibilityState') === 'hidden', 'The tab is really hidden behind another one'); const hidden = await work(); test(hidden.ms < 5 && hidden.drawn === 0, `A hidden tab: ${says(hidden)}`)
    const before = await page.run('globalThis.drawn'); for (let i = 0; i < 40; i++) { await page.run(`{ globalThis.host.other([{ edit: 'setCells', at: 'Model!C5', values: [[${500 + i}]] }]) }`); await pause(20) }; await pause(500)
    test(await page.run('globalThis.drawn') === before, 'Forty changes by another person while it is hidden draw nothing'); await page.front(); await pause(500); const seen = await page.run("[...document.querySelectorAll('[role=gridcell]')].find((c) => /-r5c3$/.test(c.id))?.textContent.trim()"); test(seen === '539.0' && await page.run('globalThis.drawn') > before, `Back in front, the last of them is on the screen: ${seen}`)
  } finally { for (const socket of sockets) socket.close(); const ended = new Promise((go) => { chrome.once('exit', go) }); chrome.kill(); await ended; await served.close(); await rm(folder, { recursive: true, force: true, maxRetries: 5, retryDelay: 200 }) }
}

async function letters() {
  console.log('From a key to the picture of it, in 100,000 cells')
  const served = await servePage()
  try {
    const { page } = await served.open('large', { width: 1440, height: 900 })
    await page.evaluate(() => { globalThis.times = []; document.querySelector('textarea.ao-sheet-field').addEventListener('keydown', () => { const from = performance.now(); requestAnimationFrame(() => { const port = new MessageChannel(); port.port1.onmessage = () => { globalThis.times.push(performance.now() - from) }; port.port2.postMessage('') }) }, true) })
    await page.mouse.click(300, 300); await pause(400)
    const took = async (keys, between) => { const each = []; for (const key of keys) { await page.evaluate(() => { globalThis.times = [] }); await page.keyboard.press(key); await pause(between); each.push(...await page.evaluate(() => globalThis.times)) } return each.sort((a, b) => a - b) }
    const says = (list) => `${list.length} timed, ${half(list)?.toFixed(0)} ms in the middle, ${list.at(-1)?.toFixed(0)} at most`
    const typed = await took([...'Revenue after tax 123'].slice(0, 20).map((letter) => letter === ' ' ? 'Space' : letter), 120), [entered, arrows] = [await took(Array.from({ length: 10 }, (_, i) => i % 2 === 0 ? 'Enter' : '7'), 200), await took(Array.from({ length: 20 }, () => 'ArrowDown'), 60)]
    test(typed.length === 20, 'Each of 20 letters was timed'); judged(typed.at(-1) <= 50, `A letter, the slowest of 20 within 50 ms: ${says(typed)}`)
    judged(entered.length === 10 && entered.at(-1) <= 100, `Enter and the letter after it within 100 ms: ${says(entered)}`); judged(arrows.length === 20 && arrows.at(-1) <= 50, `An arrow within 50 ms: ${says(arrows)}`)
  } finally { await served.close() }
}
async function opening() {
  console.log('The largest real models, only timed')
  const folder = fileURLToPath(new URL('../../../test-files/', import.meta.url)), files = await Promise.all((await readdir(folder)).filter((name) => name.endsWith('.xlsx') && !name.startsWith('~')).map(async (name) => ({ name, size: (await stat(join(folder, name))).size }))), served = await servePage()
  try {
    test(files.length > 0, `${files.length} models are there`)
    for (const { name } of files.sort((a, b) => b.size - a.size).slice(0, 3)) {
      const { page, errors, close } = await served.open(undefined, { width: 1440, height: 900 }), ms = await page.evaluate(async (what) => { const from = performance.now(), frame = () => new Promise((go) => requestAnimationFrame(go)); await globalThis.openFixture(what); await frame(); await frame(); return performance.now() - from }, name)
      test(await page.locator('[role=gridcell]').first().waitFor({ state: 'attached', timeout: 10_000 }).then(() => errors.length === 0, () => false), `${errors.length} errors, and cells are there`); judged(ms <= 5_000, `A large model is open after ${(ms / 1_000).toFixed(1)} s, and the limit is 5`)
      await close()
    }
  } finally { await served.close() }
}

const things = { small: 'A small model', large: '100,000 cells', busy: '100,000 cells with rules and charts' }
const versions = {
  ours: undefined, same: undefined,
  everywhere: { file: 'grid-paint.ts', from: 'paintHeads(context, view, panes)', to: 'paintHeads(context, view, panes)\n    drawnAgain(() => { for (const pane of panes.list) within(context, pane.frame, () => { paintChoice(context, view, panes, pane) }) })', end: 'function drawnAgain(once) { const until = performance.now() + 0.9; while (performance.now() < until) once() }' },
  charts: { file: 'layout/drawn-objects.ts', from: 'const made = this.#make(drawing, frame)', to: 'chartTwice(() => this.#make(drawing, frame))\n    const made = this.#make(drawing, frame)', end: 'function chartTwice(make) { make(); make() }' },
}
async function mainBranch() {
  const root = fileURLToPath(new URL('../../../', import.meta.url)), folder = `${await realpath(await mkdtemp(join(tmpdir(), 'sheet-main-')))}/`, archive = join(folder, 'main.tar')
  execFileSync('git', ['archive', '--format=tar', '-o', archive, 'main', 'packages'], { cwd: root, stdio: ['ignore', 'ignore', 'pipe'] })
  execFileSync('tar', ['-xf', archive, '-C', folder])
  await symlink(join(root, 'node_modules'), join(folder, 'node_modules'))
  for (const name of await readdir(join(folder, 'packages'))) if ((await readdir(join(root, 'packages', name)).catch(() => [])).includes('node_modules')) await symlink(join(root, 'packages', name, 'node_modules'), join(folder, 'packages', name, 'node_modules'))
  return folder
}
async function slower() {
  console.log('The same work in two versions, in turns')
  const main = await mainBranch(), all = await Promise.all([...Object.entries(versions), ['main', undefined]].map(async ([name, mistake]) => [name, await servePage(mistake, 'sheet', { readable: true, ...(name === 'main' ? { at: main } : {}) })]))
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
    const since = {}; for (const what of Object.keys(things)) since[what] = await compare(pages.main[what], pages.ours[what]); judged(Object.values(since).every((r) => !r.worse), `These files are not slower than the main branch: ${said(since)}`)
    const every = await against('everywhere'); judged(Object.values(every).every((r) => r.worse), `A picture that takes a little longer is noticed in every kind of file: ${said(every)}`)
    const cause = await grew('everywhere', 'large'); test(cause.some(([name]) => name === 'drawnAgain'), `What grew most: ${cause.map(([name, ms]) => `${name} +${ms.toFixed(0)} ms`).join(', ')}`)
    const only = await against('charts'); judged(only.busy.worse && !only.small.worse && !only.large.worse, `A chart that is made three times is noticed, and only in the file with charts: ${said(only)}`)
    const chart = await grew('charts', 'busy'); test(chart.some(([name]) => name === 'chartTwice'), `What grew most: ${chart.map(([name, ms]) => `${name} +${ms.toFixed(0)} ms`).join(', ')}`)
  } finally { for (const [, served] of all) await served.close(); await rm(main, { recursive: true, force: true }) }
}
const groups = { scroll, rest, letters, opening, slower }
for (const [name, go] of Object.entries(groups)) if (asked === undefined || asked === name) await go()
console.log(`${problems} problems${undecided ? ', and something was not decided because the computer was busy' : ''}`)
process.exitCode = problems > 0 ? 1 : undecided ? 2 : 0
