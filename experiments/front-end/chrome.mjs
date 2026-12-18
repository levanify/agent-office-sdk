// Starts the real Chrome on this Mac, without a window and with an empty profile of its own, and talks to it as its developer tools do.
import { spawn } from 'node:child_process'
import { mkdtempSync, readFileSync, rmSync } from 'node:fs'
import { createServer } from 'node:http'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { compile, reactFolder } from './load.mjs'
const chrome = process.env.CHROME ?? '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome'
const folder = join(reactFolder(), 'node_modules'), module = (name, code) => `modules[${JSON.stringify(name)}] = (exports, module, require) => { ${code}\n}`
const library = (name, file) => module(name, readFileSync(join(folder, file), 'utf8'))

/** Runs inside the page. */
export const inPage = () => {
  const React = need('react'), { createRoot } = need('react-dom/client'), { flushSync } = need('react-dom'), { OpenFile } = need('./file.ts'), { View } = need('./view.ts'), { Workspace } = need('./grid.tsx'), make = React.createElement
  const rows = 100_000, columns = 20, shown = 41, high = 22, wide = 80, server = window.server_ = { sent: [], typing: [], texts: new Map(), get held() { return [...new Set([...this.typing, ...this.texts.values()])].sort() } }
  const newFile = (r, c) => new OpenFile(r, c, { send: (text) => { server.sent.push({ ...text, kept: server.held.includes(text.at) }); server.typing = server.typing.filter((x) => x !== text.at); server.texts.set(text.id, text.at) }, hold: (at) => { server.typing.push(at) }, letGo: (at) => { server.typing = server.typing.filter((x) => x !== at) } })
  const file = newFile(rows, columns), cells = new Map()
  for (let r = 0; r < 4000; r++) for (let c = 0; c < columns; c++) cells.set(`${c}:${r}`, c ? ((r * 7919 + c * 104729) % 100000 / 7).toLocaleString('en', { maximumFractionDigits: 1 }) : `Line ${r}`)
  let version = 0; window.receive = (changed) => { file.receive(++version, changed); return version }; receive(cells)
  let measureAll = false, frameTime = 0; const pictures = []; window.file_ = file; window.cells_ = cells
  const paint = (canvas, view) => {
    const f = view.file, g = canvas.getContext('2d', { alpha: false }), top = view.top(), first = Math.floor(top), shift = (top - first) * high, { doing } = f.editor()
    if (canvas.width !== 1600 * 2) { canvas.width = 1600 * 2; canvas.height = 900 * 2; g.scale(2, 2) }
    g.fillStyle = '#fff'; g.fillRect(0, 0, 1600, 900); g.font = '12px Arial'; g.textBaseline = 'middle'
    for (let r = 0; r <= shown; r++) { const y = r * high - shift; if ((first + r) % 5 === 0) { g.fillStyle = '#eef3fb'; g.fillRect(0, y, 1600, high) } }
    g.fillStyle = '#1b1b1b'
    for (let c = 0; c < f.columns; c++) { g.textAlign = c ? 'right' : 'left'; const x = c ? (c + 1) * wide - 6 : 6; for (let r = 0; r <= shown; r++) { const at = `${c}:${first + r}`, text = doing.kind === 'typing' && doing.at === at ? doing.text : f.cell(at); if (measureAll) for (let i = 0; i < 12; i++) { g.font = `${12 + i / 100}px Arial`; g.measureText(text) } g.fillText(text, x, r * high - shift + high / 2) } }
    g.strokeStyle = '#d9d9d9'; g.lineWidth = 1; g.beginPath(); for (let r = 0; r <= shown; r++) { const y = Math.round(r * high - shift) + 0.5; g.moveTo(0, y); g.lineTo(1600, y) } for (let c = 1; c <= columns; c++) { g.moveTo(c * wide + 0.5, 0); g.lineTo(c * wide + 0.5, 900) } g.stroke()
    const [c, r] = doing.at.split(':').map(Number); g.strokeStyle = '#1a66d6'; g.lineWidth = 2; g.strokeRect(c * wide + 1, (r - top) * high + 1, wide - 1, high - 1)
    pictures.push({ time: frameTime, top })
  }
  const work = [], timed = (go) => (now) => { frameTime = now; const from = performance.now(); go(); work.push(performance.now() - from) }
  const screen = { rowHeight: high, columnWidth: wide, paint: (canvas, view) => paint(canvas, view), frame: (go) => { const id = requestAnimationFrame(timed(go)); return () => cancelAnimationFrame(id) } }
  const view = window.view_ = new View('main', file, screen, shown), box = document.body.appendChild(document.createElement('div')), root = createRoot(box)
  // The other way to draw a grid: every cell is an element that React keeps.
  const Cells = ({ top }) => make('div', { style: { position: 'relative', height: 900, overflow: 'hidden' } }, Array.from({ length: shown + 1 }, (_, r) => make('div', { key: Math.floor(top) + r, style: { position: 'absolute', top: (r - top % 1) * high, height: high, display: 'flex', font: '12px Arial' } }, Array.from({ length: columns }, (_, c) => make('span', { key: c, style: { width: wide, textAlign: c ? 'right' : 'left', borderRight: '1px solid #d9d9d9', borderBottom: '1px solid #d9d9d9' } }, file.cell(`${c}:${Math.floor(top) + r}`))))))
  const calculate = (ms) => { const until = performance.now() + ms; let x = 1; while (performance.now() < until) x = Math.sqrt(x + 1); return x }
  const worker = new Worker(URL.createObjectURL(new Blob([`onmessage = (e) => { (${calculate})(e.data); postMessage(new Map([['1:5', 'new']])) }`]))); worker.onmessage = (e) => receive(e.data)
  const long = []; new PerformanceObserver((l) => { for (const e of l.getEntries()) long.push(e.duration) }).observe({ type: 'long-animation-frame' })
  // The same work, with nothing to wait for in between. It shows whether the slowdown that we ask for is real.
  window.steady = () => { const canvas = document.createElement('canvas'); paint(canvas, view); const times = []; for (let i = 0; i < 60; i++) { const from = performance.now(); paint(canvas, view); times.push(performance.now() - from) } const maths = performance.now(); let x = 1; for (let i = 0; i < 2e7; i++) x = Math.sqrt(x + i); return { paint: times.sort((a, b) => a - b)[30], maths: performance.now() - maths + x * 0 } }
  // Opens and closes small files, as a person does all day. Nothing of them should stay.
  window.openAndClose = (times) => { for (let i = 0; i < times; i++) { const small = new View('small', newFile(200, 10), screen, 20); flushSync(() => root.render(make(Workspace, { key: i, view: small }))); flushSync(() => root.render(null)) } }
  // From the moment of the key press until the picture that follows it is finished. Every letter gives one time, also a quick one.
  window.show = () => { flushSync(() => root.render(make(Workspace, { view }))); document.querySelector('[role=grid]').focus(); if (window.waits) { waits.length = 0; return } window.waits = []; const after = new MessageChannel(), began = []; after.port1.onmessage = () => waits.push(performance.now() - began.shift()); addEventListener('keydown', (e) => { began.push(e.timeStamp); requestAnimationFrame(() => requestAnimationFrame(() => after.port2.postMessage(0))) }, true) }
  window.said = () => document.querySelector('output').textContent
  // Chrome saves up what a canvas is told, and works it off once every 70 pictures or so, in 50 ms. Drawing on and on would measure that. Setting the width throws the pile away, and that is not timed.
  window.paints = (parts) => { const canvas = window.sheet_ ??= document.createElement('canvas'); let took = 0; for (let i = 0; i < parts; i++) { canvas.width = canvas.width; const from = performance.now(); for (let k = 0; k < 20; k++) paint(canvas, view); took += performance.now() - from } return took / parts / 20 }
  // What a person does in a minute, one thing after the other, without waiting for the screen. This is what two versions are compared on.
  let session
  window.rounds = (n) => {
    if (!session) { const queue = [], own = newFile(rows, columns), mine = new View('session', own, { ...screen, frame: (go) => { queue.push(go); return () => { queue.splice(queue.indexOf(go), 1) } } }, shown), place = document.body.appendChild(document.createElement('div')); place.style.cssText = 'position:absolute;left:-5000px'; own.receive(1, cells); flushSync(() => createRoot(place).render(make(Workspace, { view: mine }))); session = { own, mine, at: 0, id: 0, version: 1, next: () => { for (const go of queue.splice(0)) go() } } }
    const { own, mine, next } = session, from = performance.now()
    for (let i = 0; i < n; i++) { const row = (session.at += 3) % 3000
      for (let k = 0; k < 6; k++) { mine.scroll(row + k / 2); next() } for (let k = 0; k < 18; k++) flushSync(next)
      flushSync(() => own.do({ kind: 'pick', at: `3:${row + 5}` })); next(); for (const letter of '125') { flushSync(() => own.do({ kind: 'key', letter })); next() } flushSync(() => own.do({ kind: 'enter' })); next()
      flushSync(() => own.answered('accepted', ++session.id, ++session.version, new Map([[`3:${row + 5}`, '125']]))); flushSync(() => own.receive(++session.version, new Map(Array.from({ length: 40 }, (_, r) => [`4:${row + r}`, String(i + r)])))); next() }
    return (performance.now() - from) / n
  }
  /** Every frame of the screen while something goes on, and every picture that was finished. `each` is called once a frame. */
  const record = (frames, each) => new Promise((done) => {
    const times = [], asked = []
    const move = (now) => { times.push(now); if (times.length > frames) { done({ times, asked, pictures: pictures.slice(), work: [...work], long: [...long] }); return } const to = each(times.length); if (to !== undefined) asked.push(to); requestAnimationFrame(move) }
    setTimeout(() => { pictures.length = 0; work.length = 0; long.length = 0; requestAnimationFrame(move) }, 300)
  })
  window.empty = (frames) => record(frames, () => undefined)
  window.scroll_ = (kind, frames) => {
    measureAll = kind === 'slow'; let top = 0
    flushSync(() => root.render(kind === 'elements' ? make(Cells, { top }) : make(Workspace, { view })))
    return record(frames, (i) => {
      if (kind === 'pauses') {          // half a second of scrolling, then a rest in which the copy for screen readers follows. Others go on working, and the person types.
        const moves = i % 60 < 30; if (moves) view.scroll(top += 1.5)
        if (i % 7 === 0) receive(new Map(Array.from({ length: 200 }, (_, k) => [`${k % 19 + 1}:${Math.floor(top) + Math.floor(k / 19)}`, String(i + k)])))
        if (i % 9 === 0) document.querySelector('[role=grid]').dispatchEvent(new KeyboardEvent('keydown', { key: i % 45 ? '7' : 'Enter', bubbles: true }))
        return moves ? top : undefined
      }
      top += 1.5
      if (kind === 'elements') timed(() => flushSync(() => root.render(make(Cells, { top }))))(0); else view.scroll(top)
      if (kind === 'calculate here' && i % 30 === 0) calculate(80)
      if (kind === 'calculate beside' && i % 30 === 0) worker.postMessage(80)
      return top })
  }
}
/** The whole page as one script. `change` makes a wrong version on purpose. */
export const bundle = (change = (code) => code) => ['const modules = {}, loaded = {}, process = { env: { NODE_ENV: "production" } }; const need = (name) => { if (loaded[name]) return loaded[name].exports; const module = loaded[name] = { exports: {} }; modules[name](module.exports, module, need); return module.exports }',
  library('react', 'react/cjs/react.production.js'), library('scheduler', 'scheduler/cjs/scheduler.production.js'), library('react-dom', 'react-dom/cjs/react-dom.production.js'), library('react-dom/client', 'react-dom/cjs/react-dom-client.production.js'),
  ...['states.ts', 'file.ts', 'view.ts', 'hooks.ts', 'grid.tsx'].map((f) => module(`./${f}`, `const h = require('react').createElement; ${change(compile(f), f)}`)), `(${change(String(inPage), 'page')})()`].join('\n')

export async function withChrome(versions, use) {
  const scripts = Object.fromEntries(Object.entries(versions).map(([name, change]) => [name, bundle(change)]))
  const server = createServer((q, r) => { const name = decodeURIComponent(q.url.slice(1)); const code = scripts[name.replace(/\.js$/, '')]; r.setHeader('content-type', name.endsWith('.js') ? 'text/javascript' : 'text/html'); r.end(name.endsWith('.js') ? code : `<!doctype html><style>canvas{width:1600px;height:900px;display:block}table{position:absolute;left:-9999px}body{margin:0;overflow:hidden}output{display:block;height:20px;font:12px Arial}[role=grid]{outline:none}</style><body><script src="/${encodeURIComponent(name)}.js"></script>`) })
  await new Promise((go) => server.listen(0, '127.0.0.1', go))
  const profile = mkdtempSync(join(tmpdir(), 'frames-'))
  const browser = spawn(chrome, ['--headless=new', `--user-data-dir=${profile}`, '--remote-debugging-port=0', '--window-size=1600,1100', '--no-first-run', '--disable-extensions', '--disable-background-networking', '--disable-sync', '--disable-component-update', '--force-device-scale-factor=1', 'about:blank'], { stdio: ['ignore', 'ignore', 'pipe'] })
  try {
    const address = await new Promise((go, fail) => { let log = ''; browser.stderr.on('data', (d) => { const m = /ws:\/\/[^\s]+/.exec(log += d); if (m) go(m[0]) }); browser.on('exit', () => fail(new Error(`Chrome stopped: ${log.slice(-300)}`))); setTimeout(() => fail(new Error('Chrome did not start')), 15_000).unref() })
    const socket = new WebSocket(address), waiting = new Map(); let count = 0
    await new Promise((go, fail) => { socket.onopen = go; socket.onerror = fail })
    const heard = new Map(); socket.onmessage = ({ data }) => { const m = JSON.parse(data); if (m.method) heard.get(`${m.sessionId} ${m.method}`)?.(m.params); if (!waiting.has(m.id)) return; const [go, fail] = waiting.get(m.id); waiting.delete(m.id); m.error ? fail(new Error(m.error.message)) : go(m.result) }
    const ask = (method, params = {}, sessionId) => new Promise((go, fail) => { const id = ++count; waiting.set(id, [go, fail]); socket.send(JSON.stringify({ id, method, params, sessionId })) })
    const open = async (version) => {
      const { targetId } = await ask('Target.createTarget', { url: `http://127.0.0.1:${server.address().port}/${encodeURIComponent(version)}` }), { sessionId } = await ask('Target.attachToTarget', { targetId, flatten: true })
      const send = (method, params) => ask(method, params, sessionId)
      const run = async (expression) => { const { result, exceptionDetails } = await send('Runtime.evaluate', { expression, awaitPromise: true, returnByValue: true }); if (exceptionDetails) throw new Error(exceptionDetails.exception?.description ?? exceptionDetails.text); return result.value }
      const listen = (method, go) => heard.set(`${sessionId} ${method}`, go)
      await send('Performance.enable'); await send('Page.enable'); await send('Page.bringToFront')
      for (let i = 0; i < 50 && !(await run('typeof window.scroll_ === "function"')); i++) await new Promise((go) => setTimeout(go, 100))
      const metrics = async () => Object.fromEntries((await send('Performance.getMetrics')).metrics.map((m) => [m.name, m.value]))
      /** What Chrome itself says about every frame that it showed, or had to leave out, while something runs. */
      const presented = async (go) => {
        const states = {}, over = new Promise((done) => listen('Tracing.tracingComplete', done)); listen('Tracing.dataCollected', ({ value }) => { for (const { name, ph, args } of value) if (name === 'PipelineReporter' && ph === 'b' && args.frame_reporter) { const { state, affects_smoothness } = args.frame_reporter, key = state === 'STATE_DROPPED' ? affects_smoothness ? 'dropped' : 'skipped' : state.startsWith('STATE_PRESENTED') ? 'shown' : 'nothing new'; states[key] = (states[key] ?? 0) + 1 } })
        await send('Tracing.start', { transferMode: 'ReportEvents', traceConfig: { includedCategories: ['disabled-by-default-devtools.timeline.frame'] } })
        const value = await go(); await send('Tracing.end'); await over; return { value, shown: states.shown ?? 0, dropped: states.dropped ?? 0 }
      }
      return { send, run, metrics, listen, presented, close: () => ask('Target.closeTarget', { targetId }) }
    }
    return await use(open)
  } finally { browser.kill(); server.close(); await new Promise((go) => setTimeout(go, 500)); rmSync(profile, { recursive: true, force: true }) }
}
