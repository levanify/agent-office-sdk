// node experiments/front-end/correct.mjs
// Does the editor show the right thing? After every step, in real Chrome, with real keys, clicks and scrolling, these must all agree with a ledger that shares no code with the editor:
// the text that was drawn, the pixels on the screen, what a screen reader is told, where the keyboard is, and what was sent to the server.
import { withChrome } from './chrome.mjs'
import { asked, field, ledger, record, waiting } from './ledger.mjs'
import { randomFrom } from '../random.mjs'
let problems = 0; const test = (ok, text) => { if (!ok) problems++; console.log(`  ${ok ? 'passes ' : 'PROBLEM'}  ${text}`) }
const swap = (where, a, b) => (code, name) => { if (name !== where) return code; if (!code.includes(a)) throw new Error(`Nothing to change: ${a}`); return code.replace(a, b) }
const ink = "g.fillStyle = '#1b1b1b'\n"
const wrong = {
  'The picture is one row off after scrolling by half a row': swap('page', 'first = Math.floor(top), shift', 'first = Math.round(top), shift'),
  'A cell that someone else changed is not drawn again': swap('view.ts', 'if (this.shows(changed))', 'if (changed.size !== 1)'),
  'The screen reader hears the old cell': swap('file.ts', '`at ${was.doing.at}`, `at ${is.doing.at}`', '`at ${was.doing.at}`'),
  'Escape keeps the text': swap('states.ts', "case 'escape': return doing.kind === 'typing' ? { ...s, doing: look(doing.at) } : s", "case 'escape': return s"),
  'The last column is cut off': swap('page', 'for (let c = 0; c < f.columns; c++) { g.textAlign', 'for (let c = 0; c < f.columns - 1; c++) { g.textAlign'),
  'Letters are lost while another person holds any cell': swap('states.ts', "case 'key': return doing.kind === 'typing' ?", "case 'key': return doing.kind === 'typing' && s.others.length ? s : doing.kind === 'typing' ?"),
  'A refused number stays on the screen': swap('file.ts', 'this.#waiting = waiting;', 'for (const [id, text] of waiting) this.#saved.set(id, text); this.#waiting = waiting;'),
  'Every fifth row has text in the colour of its background': swap('page', 'g.fillText(text, x,', "g.fillStyle = (first + r) % 5 ? '#1b1b1b' : '#eef3fb'; g.fillText(text, x,"),
  'Something is painted over two columns': swap('page', "g.strokeStyle = '#d9d9d9'; g.lineWidth = 1;", "g.fillStyle = '#fff'; g.fillRect(401, 0, 158, 900); g.strokeStyle = '#d9d9d9'; g.lineWidth = 1;"),
  'The decimal point is covered in one row': swap('page', 'g.fillText(text, x, r * high - shift + high / 2)', "g.fillText(text, x, r * high - shift + high / 2); if (r === 7 && text.includes('.')) { const w = g.measureText(text.slice(text.indexOf('.'))).width, d = g.measureText('.').width; g.fillStyle = (first + r) % 5 ? '#fff' : '#eef3fb'; g.fillRect(x - w, r * high - shift + 3, d, 16); g.fillStyle = '#1b1b1b' }"),
  'The row that is half visible at the top has no text': swap('page', ink, `${ink}    g.save(); g.beginPath(); g.rect(0, shift ? high - shift : 0, 1600, 900); g.clip();`),
  'An answer that comes late puts the old number back': swap('file.ts', 'version < this.#seen', 'false'),
  'The cell is given back before its text is sent': swap('file.ts', 'text.id > was.made);', 'text.id > was.made); if (now.length) this.#server.letGo(was.doing.at);'),
  'A cell that nobody types in any more is kept': swap('file.ts', 'this.#server.letGo(was.doing.at);', '{}'),
  'A text is sent twice': swap('file.ts', 'this.#server.send(text)', '{ this.#server.send(text); this.#server.send(text) }'),
  'Backspace does nothing': swap('states.ts', 'doing.text.slice(0, -1)', 'doing.text'),
  'The Escape that ends typing also closes a question nobody has read': swap('grid.tsx', 'return; event.preventDefault(); if', 'return; if'),
  'Command and C type a letter': swap('grid.tsx', 'if (metaKey || ctrlKey)', 'if (false)'),
  'The lower part is clipped away': swap('page', ink, `${ink}    g.save(); g.beginPath(); g.rect(0, 0, 1600, 700); g.clip();`),
  'The chosen cell is not marked': swap('page', 'g.strokeRect(c * wide + 1', 'if (false) g.strokeRect(c * wide + 1'),
  'What is being typed is not drawn': swap('page', "doing.kind === 'typing' && doing.at === at ? doing.text : f.cell(at)", 'f.cell(at)'),
  'A click lands one row too low': swap('view.ts', 'y / this.screen.rowHeight)', 'y / this.screen.rowHeight + 1)'),
  'The question is in the page and nobody can see it': swap('view.ts', 'box.showModal(); box.focus();', ''),
  'The question can be seen through': swap('view.ts', 'box.showModal(); box.focus();', "box.style.opacity = '0'; box.showModal(); box.focus();"),
  'The words of the question have the colour of its background': swap('view.ts', 'box.showModal(); box.focus();', "box.style.color = '#fff'; box.showModal(); box.focus();"),
  'A click that brings up a question also takes the keyboard away from it': swap('grid.tsx', 'event.preventDefault(); view.takeKeys();', ''),
  'After a question the keyboard goes nowhere': swap('view.ts', 'box.close();', ''),
  'A wrong picture is shown for one frame': swap('view.ts', 'this.screen.paint(this.#canvas, this);', 'this.screen.paint(this.#canvas, this); if (!this.late) { this.late = true; const top = this.#top; this.#top += 1; this.screen.paint(this.#canvas, this); this.#top = top; this.#ask(true); } else this.late = false;'),
}
/** Runs inside the page. It writes down every picture: each text, and where it really lands after every move and scale. */
const watch = () => {
  const pen = CanvasRenderingContext2D.prototype, { fillText, fillRect } = pen, pictures = []; let cells
  pen.fillRect = function (x, y, w, h) { if (w === 1600 && h === 900) pictures.push(cells = new Map()); return fillRect.call(this, x, y, w, h) }
  pen.fillText = function (text, x, y) { if (text) { const p = this.getTransform().transformPoint(new DOMPoint(x, y)); cells.set(`${Math.round(p.x * 5) / 10},${Math.round(p.y * 5) / 10}`, `${this.textAlign} ${text}`) } return fillText.call(this, text, x, y) }
  const frame = () => new Promise((go) => requestAnimationFrame(go)), short = (list) => [...list].map(([at, text]) => `${at} ${text}`).sort().join('\n')
  window.look = async (frames) => { for (let i = 0; i < frames; i++) await frame(); const seen = pictures.splice(0).map(short), dialog = document.querySelector('dialog'), active = document.activeElement
    window.last_ = seen.at(-1) ?? window.last_
    return { drawn: window.last_, earlier: seen.slice(0, -1), lines: [...document.querySelectorAll('tr')].map((r) => [Number(r.getAttribute('aria-rowindex')) - 1, [...r.children].map((c) => c.textContent)]), chosen: [...document.querySelectorAll('[aria-selected=true]')].map((c) => c.id), at: document.querySelector('[role=grid]').getAttribute('aria-activedescendant'),
      bar: document.querySelector('output').textContent, question: dialog ? dialog.querySelector('p').textContent : '', keyboard: active.getAttribute('role') ?? active.localName, sent: server_.sent.splice(0), held: [...server_.held] } }
  /** Looks at a photograph of the screen. `must` says for each cell which text belongs there. We draw that text ourselves beside it and compare the two point by point, so a covered decimal point counts.
   *  A row that is only half on the screen is compared as far as it can be seen. It gives back the first cell that is not right. */
  window.judge = async (photo, must, chosen, first, shift, y0) => {
    const image = await createImageBitmap(await (await fetch(`data:image/png;base64,${photo}`)).blob()), { width, height } = image, picture = (w, h) => new OffscreenCanvas(w, h).getContext('2d', { willReadFrequently: true }), g = picture(width, height); g.drawImage(image, 0, 0); const { data } = g.getImageData(0, 0, width, height)
    const light = (d, x, y) => { const i = (y * width + x) * 4, part = (v) => v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4; return 0.2126 * part(d[i] / 255) + 0.7152 * part(d[i + 1] / 255) + 0.0722 * part(d[i + 2] / 255) }
    const big = picture(width * 2, height * 2), rows = must.map((texts, r) => { const top = y0 + r * 22 - shift, from = Math.max(y0, Math.round(top) + 4), to = Math.min(y0 + 900, height, Math.round(top) + 19); return { texts, r, top, from, to } }).filter(({ from, to }) => to - from > 2)
    big.scale(2, 2); big.font = '12px Arial'; big.textBaseline = 'middle'
    for (const { texts, top, from, to } of rows) for (let c = 0; c < 20; c++) { const i = (from * width + c * 80 + 4) * 4; big.fillStyle = `rgb(${data[i]} ${data[i + 1]} ${data[i + 2]})`; big.fillRect(c * 80 + 2, from - 1, 76, to - from + 2); big.fillStyle = '#1b1b1b'; big.textAlign = c ? 'right' : 'left'; big.save(); big.beginPath(); big.rect(0, y0, 1600, 900); big.clip(); big.fillText(texts[c], c ? c * 80 + 74 : 6, top + 11); big.restore() }
    const small = picture(width, height); small.drawImage(big.canvas, 0, 0, width, height); const { data: right } = small.getImageData(0, 0, width, height); let most = 0
    for (const { texts, r, top, from, to } of rows) for (let c = 0; c < 20; c++) { const text = texts[c], x0 = c * 80, where = `${c}:${first + r}`, back = light(data, x0 + 4, from), middle = Math.round(top) + 11; let best = 1
      if (middle >= y0 && middle < y0 + 900) { const i = (middle * width + x0 + 1) * 4, marked = data[i + 2] - data[i] > 100; if (marked !== (where === chosen)) return `${where} is ${marked ? '' : 'not '}marked as chosen` }
      for (let y = from; y < to; y++) for (let x = x0 + 3; x < x0 + 77; x++) { const here = light(data, x, y), off = Math.abs(Math.sqrt(here) - Math.sqrt(light(right, x, y))); most = Math.max(most, off); if (off > 0.05) return `${where} should show "${text}", and differs at ${x - x0},${y - Math.round(top)} by ${off.toFixed(2)}`; best = Math.max(best, (Math.max(here, back) + 0.05) / (Math.min(here, back) + 0.05)) }
      if (text.trim() && to - from === 15 && best < 4.5) return `${where} should show "${text}", and the contrast is ${best.toFixed(1)}` }
    window.off_ = Math.max(window.off_ ?? 0, most); return ''
  }
  /** The same for the question: its words and both buttons must be there to read, each as wide as its text. A button that cannot be used may be paler. */
  window.judgeQuestion = async (photo) => {
    const image = await createImageBitmap(await (await fetch(`data:image/png;base64,${photo}`)).blob()), g = new OffscreenCanvas(image.width, image.height).getContext('2d'); g.drawImage(image, 0, 0); const { data, width } = g.getImageData(0, 0, image.width, image.height)
    const light = (x, y) => { const i = (y * width + x) * 4, part = (v) => v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4; return 0.2126 * part(data[i] / 255) + 0.7152 * part(data[i + 1] / 255) + 0.0722 * part(data[i + 2] / 255) }
    for (const part of document.querySelectorAll('dialog p, dialog button')) { const text = document.createRange(); text.selectNodeContents(part); const box = text.getBoundingClientRect(), [left, top, right, bottom] = [box.left, box.top, box.right, box.bottom].map(Math.round), back = light(left - 3, top + 2); let from = Infinity, to = -1, best = 1
      for (let y = top; y < bottom; y++) for (let x = left - 1; x <= right; x++) { const here = light(x, y), contrast = (Math.max(here, back) + 0.05) / (Math.min(here, back) + 0.05); if (contrast > 1.4) { from = Math.min(from, x); to = Math.max(to, x) } best = Math.max(best, contrast) }
      if (best < (part.disabled ? 1.5 : 4.5)) return `"${part.textContent}" has a contrast of ${best.toFixed(1)}`
      if (Math.abs(from - left) > 4 || Math.abs(to - right) > 4) return `"${part.textContent}" should go from ${left} to ${right}, and goes from ${from} to ${to}` }
    return ''
  }
}
const why = { locked: 'someone else is typing there', deleted: 'that cell was deleted', refused: 'the server did not accept it' }
async function walk(page, steps, seed) {
  await page.run(`(${watch})()`); await page.run('show()'); await page.run('look(3)')
  const saved = new Map(await page.run('[...cells_]')), { random, pick } = randomFrom(seed), did = [], got = new Map(), y0 = await page.run('document.querySelector("canvas").getBoundingClientRect().y'); const past = []; let l = ledger('0:0'), version = 1, top = 0, lines = Array.from({ length: 41 }, (_, i) => i), photos = 0, trees = 0
  const truth = (at) => waiting(l).findLast((t) => t.at === at)?.text ?? saved.get(at) ?? '', seen = (at) => field(l)?.at === at ? field(l).text : truth(at)
  const expected = () => { const first = Math.floor(top), shown = []; for (let r = 0; r <= 41; r++) for (let c = 0; c < 20; c++) { const text = seen(`${c}:${first + r}`); if (text) shown.push(`${c ? (c + 1) * 80 - 6 : 6},${Math.round((r - (top - first) + 0.5) * 22 * 10) / 10} ${c ? 'right' : 'left'} ${text}`) } return shown.sort().join('\n') }
  const mouse = (type, x, y, more) => page.send('Input.dispatchMouseEvent', { type, x, y, button: 'left', clickCount: 1, ...more }), click = async (x, y) => { await mouse('mousePressed', x, y); await mouse('mouseReleased', x, y) }
  const server = async (e) => { l = record(l, e); await page.run(`file_.do(${JSON.stringify(e)})`) }
  const say = async (message) => { past.push(message); await page.run(message) }
  let before = expected()
  for (let i = 0; i < steps; i++) {
    const first = Math.floor(top), any = () => `${random(20)}:${first + 1 + random(38)}`, kind = random(15), question = asked(l), count = l.count; let frames = 2
    if (kind < 5) { const k = pick(['7', '3', '-', '.', 'Backspace', 'Enter', 'Escape', 'Command c']), command = k === 'Command c', sign = command ? 'c' : k; did.push(`press ${k}`); for (const type of ['keyDown', 'keyUp']) await page.send('Input.dispatchKeyEvent', { type, key: sign, code: sign, modifiers: command ? 4 : 0, windowsVirtualKeyCode: { Backspace: 8, Enter: 13, Escape: 27 }[k] ?? sign.charCodeAt(0), text: type === 'keyDown' ? k.length === 1 ? k : k === 'Enter' ? '\r' : undefined : undefined })
      l = command ? l : record(l, k === 'Backspace' ? { kind: 'erase' } : k === 'Enter' ? { kind: 'enter' } : k === 'Escape' ? question ? { kind: 'leave', id: question.id } : { kind: 'escape' } : { kind: 'key', letter: k }) }
    else if (kind < 7) { const at = any(), [c, r] = at.split(':').map(Number); did.push(`click ${at}`); await click(c * 80 + 5 + random(70), y0 + (r - top) * 22 + 3 + random(16)); l = record(l, { kind: 'pick', at }) }
    else if (kind === 7) { const at = random(3) ? any() : l.at, text = random(5) ? String(random(9000) - 4000) : ''; did.push(`someone writes "${text}" in ${at}`); saved.set(at, text); await say(`file_.receive(${++version}, new Map([['${at}', '${text}']]))`) }
    else if (kind === 8) { const by = (random(40) - (top > 60 ? 30 : 10)) * 11; did.push(`turn the wheel by ${by}`); await mouse('mouseWheel', 800, 500, { deltaX: 0, deltaY: by, button: 'none' }); if (!question) { const was = top; top = Math.max(0, top + by / 22); if (top !== was) { frames = 24; lines = lines.map((_, n) => Math.floor(top) + n) } } }
    else if (kind === 9) { const [text] = waiting(l), good = random(2) === 0; did.push(`the server ${good ? 'accepts' : 'refuses'} ${text?.text ?? 'nothing'}`); if (!l.online) continue; const id = text?.id ?? 0, now = []; if (good && text) { const { at, text: value } = got.get(id); saved.set(at, value); now.push([at, value]); version++ } l = record(l, { kind: good ? 'accepted' : 'refused', id }); await say(`server_.texts.delete(${id}); file_.answered('${good ? 'accepted' : 'refused'}', ${id}, ${version}, new Map(${JSON.stringify(now)}))`) }
    else if (kind === 14 && past.length) { did.push('an old message comes once more'); await page.run(pick(past)) }
    else if (kind === 10) { const e = { kind: pick(['theyHold', 'theyLetGo', 'held', 'theyLetGo']), at: random(3) ? l.at : any() }; did.push(`${e.kind} ${e.at}`); await server(e) }
    else if (kind === 11 && random(6) === 0) { const e = { kind: 'theyDelete', at: random(2) ? l.at : any() }; did.push(`delete ${e.at}`); await server(e) }
    else if (kind === 12) { const e = { kind: l.online ? 'offline' : 'online' }; did.push(e.kind); await server(e); if (!l.online) await page.run('server_.typing = []; server_.texts.clear()') }
    else if (question) { const again = random(2) === 1; did.push(again ? 'click "Type it again"' : 'click "Leave it out"'); const [x, y] = await page.run(`(() => { const b = document.querySelectorAll('dialog button')[${Number(again)}]?.getBoundingClientRect(); return b ? [b.x + b.width / 2, b.y + b.height / 2] : [-1, -1] })()`); await click(x, y); l = record(l, again ? { kind: 'putIn', id: question.id, at: question.at } : { kind: 'leave', id: question.id }) }
    else continue
    const now = expected(), q = asked(l), mine = field(l), is = await page.run(`look(${frames})`), fail = (part) => ({ step: i + 1, part, did: did.slice(-2).join(', then ') })
    if (is.drawn !== now) return fail('the text that was drawn')
    if (is.earlier.some((p) => p !== before && p !== now)) return fail('a picture that was there for one frame')
    before = now
    if (JSON.stringify(is.lines) !== JSON.stringify(lines.map((row) => [row, Array.from({ length: 20 }, (_, c) => truth(`${c}:${row}`))]))) return fail('the copy for screen readers')
    if (JSON.stringify(is.chosen) !== JSON.stringify(lines.includes(Number(l.at.split(':')[1])) ? [`main-${l.at}`] : []) || is.at !== `main-${l.at}`) return fail('the chosen cell')
    if (is.bar !== (mine?.text ?? truth(l.at))) return fail('the formula bar')
    if (is.question !== (q ? `"${q.text}" was not saved: ${why[q.why]}` : '')) return fail('the question')
    if (is.keyboard !== (q ? 'dialog' : 'grid')) return fail(`the keyboard, which is in ${is.keyboard} and not in ${q ? 'the question' : 'the grid'}`)
    if (kind !== 12 && is.sent.some((t) => !t.kept)) return fail('a text that was sent after its cell was given back')
    if (new Set(is.sent.map((t) => t.id)).size !== is.sent.length || kind !== 12 && is.sent.some((t) => got.has(t.id))) return fail('a text that was sent twice')
    for (const text of is.sent) got.set(text.id, text); if (l.online && waiting(l).some((t) => got.get(t.id)?.at !== t.at || got.get(t.id)?.text !== t.text) || is.sent.some((t) => t.id > count && !waiting(l).some((w) => w.id === t.id))) return fail('what was sent to the server')
    if (l.online && JSON.stringify(is.held) !== JSON.stringify([...new Set([...mine ? [mine.at] : [], ...waiting(l).map((t) => t.at)])].sort())) return fail('the cells that the server keeps for us')
    if (q) { photos++; const { data } = await page.send('Page.captureScreenshot', { format: 'png' }), said = await page.run(`judgeQuestion('${data}')`); if (said) return fail(`the pixels of the question: ${said}`) }
    if (!q) { photos++; const { data } = await page.send('Page.captureScreenshot', { format: 'png' }), first = Math.floor(top), said = await page.run(`judge('${data}', ${JSON.stringify(Array.from({ length: 41 }, (_, r) => Array.from({ length: 20 }, (_, c) => seen(`${c}:${first + r}`))))}, '${l.at}', ${first}, ${(top - first) * 22}, ${y0})`); if (said) return fail(`the pixels: ${said}`) }
    if (q || i % 10 === 0) { trees++; const { nodes } = await page.send('Accessibility.getFullAXTree'), of = (role) => nodes.filter((n) => !n.ignored && n.role?.value === role), is = (n, name) => n?.properties?.find((p) => p.name === name)?.value.value
      if (q ? of('dialog')[0]?.name?.value !== 'Not saved' || !is(of('dialog')[0], 'focused') || of('button').length !== 2 || of('gridcell').length : !is(of('grid')[0], 'focused') || JSON.stringify(of('gridcell').map((n) => n.name?.value ?? '')) !== JSON.stringify(lines.flatMap((row) => Array.from({ length: 20 }, (_, c) => truth(`${c}:${row}`)))) || JSON.stringify(of('gridcell').filter((n) => is(n, 'selected')).map((n) => n.name?.value ?? '')) !== JSON.stringify(lines.includes(Number(l.at.split(':')[1])) ? [truth(l.at)] : [])) return fail('what Chrome tells a screen reader') }
  }
  return { steps, photos, trees, texts: l.count, off: await page.run('off_') }
}
// Nothing here measures time, so several browsers work side by side.
const jobs = [[11, 12, 13].map((seed) => async (open) => { const ours = await walk(await open('ours'), 400, seed); return [!ours.part, ours.part ? `ours: ${ours.part} was wrong at step ${ours.step}, after: ${ours.did}` : `${ours.steps} random steps: everything agreed after each one. ${ours.photos} photographs of the screen, ${ours.trees} looks at what a screen reader gets, ${ours.texts} texts finished. The largest difference at one point was ${ours.off.toFixed(2)}, and 0.05 is allowed`] }),
  Object.keys(wrong).map((name) => async (open) => { let r; for (const seed of [11, 12, 13, 14, 15]) { r = await walk(await open(name), 400, seed); if (r.part) break } return [!!r.part, r.part ? `"${name}" is noticed at step ${r.step}: ${r.part}` : `"${name}" is not noticed`] })].flat()
const answers = [], queue = jobs.map((job, i) => [i, job])
await Promise.all(Array.from({ length: 4 }, () => withChrome({ ours: undefined, ...wrong }, async (open) => { for (let next; (next = queue.shift());) answers[next[0]] = await next[1](open) })))
for (const [ok, text] of answers) test(ok, text)
console.log(`\n${Object.keys(wrong).length} planted mistakes, ${problems} problems`); process.exit(problems ? 1 : 0)
