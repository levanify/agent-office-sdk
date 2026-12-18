// node experiments/front-end/counts.mjs
// Counts how often each component renders, and how often the picture is drawn. A count is the same on every computer, so its limit is exact and never fails by chance.
import { forget, load, reactFolder, requireFrom } from './load.mjs'
import { asked as askedIn, field, ledger, record, waiting } from './ledger.mjs'
import { all, dispatch, live, makePage, press } from './page.mjs'
import { randomFrom } from '../random.mjs'
const doc = makePage(), need = requireFrom(reactFolder()), React = need('react'), { createRoot } = need('react-dom/client'), { flushSync } = need('react-dom')
let problems = 0; const test = (ok, text, more = '') => { if (!ok) problems++; console.log(`  ${ok ? 'passes ' : 'PROBLEM'}  ${text}${ok ? '' : `  ${more}`}`) }

const counts = {}, counted = new Map()
/** Every component is wrapped as it is used, so the components know nothing about being counted. */
const h = (type, ...rest) => { if (typeof type !== 'function') return React.createElement(type, ...rest)
  if (!counted.has(type)) { const name = type.name; counted.set(type, Object.defineProperty((props) => { counts[name] = (counts[name] ?? 0) + 1; return type(props) }, 'name', { value: name })) }
  return React.createElement(counted.get(type), ...rest) }
/** How often React asked a part of the file for its value. Waking everyone renders nothing extra, but it costs time with every cell on the screen. */
let asked = 0
const react = { ...React, useSyncExternalStore: (follow, read) => React.useSyncExternalStore(follow, () => { asked++; return read() }) }
const during = (go) => { asked = 0; for (const k of Object.keys(counts)) delete counts[k]; flushSync(go); return Object.entries(counts).map(([k, n]) => `${k} ${n}`) }
/** A screen whose frames come when the test says so. */
function makeScreen() { const frames = [], screen = { rowHeight: 22, columnWidth: 80, painted: 0, paint() { screen.painted++ }, frame(go) { frames.push(go); return () => { const i = frames.indexOf(go); if (i >= 0) frames.splice(i, 1) } }, next: () => frames.splice(0).forEach((go) => go()), waiting: () => frames.length }; return screen }
const settle = (screen) => { for (let i = 0; i < 24; i++) flushSync(() => screen.next()) }
async function start({ rows = 1000, change, strict } = {}) {
  forget(); counted.clear()
  const given = { react, h }, { OpenFile } = await load('file.ts', given, change), { View } = await load('view.ts', given, change), { Workspace } = await load('grid.tsx', given, change)
  const sent = [], held = [], server = { send: (text) => sent.push(text), hold: (at) => held.push(at), letGo: (at) => held.splice(held.indexOf(at), 1) }
  const file = new OpenFile(rows, 10, server), box = doc.body.appendChild(doc.createElement('div')), screen = makeScreen(), view = new View('one', file, screen, 30)
  const root = createRoot(box), show = (...views) => h(strict ? React.StrictMode : React.Fragment, null, ...views.map((v) => h(Workspace, { key: v.name, view: v })))
  const opened = during(() => root.render(show(view))); settle(screen)
  return { file, view, View, box, screen, opened, root, show, sent, held, Workspace, find: (name) => all(box, name)[0], grid: () => all(box, 'div').find((d) => d.attributes.role === 'grid'), close: () => { flushSync(() => root.unmount()); doc.body.removeChild(box) } }
}
/** Less work is never a problem, and whether the picture is right is checked somewhere else. The picture itself must come exactly as often as it says. */
const parts = (text) => Object.fromEntries(text === 'nothing' ? [] : text.split(', ').map((p) => p.split(' ')).map(([name, n]) => [name, Number(n)])), within = (found, limit) => { const is = parts(found), may = parts(limit); return !found.includes('asked') && Object.entries(is).every(([name, n]) => n <= (may[name] ?? 0)) && (is.picture ?? 0) === (may.picture ?? 0) }
const line = (parts) => [...parts].sort().join(', ') || 'nothing'
const doing = (t, go) => { const before = t.screen.painted, parts = during(go); flushSync(() => t.screen.next()); const drawn = t.screen.painted - before; return line([...parts, ...drawn ? [`picture ${drawn}`] : []]) }

/** What each thing a person does may cost, with the picture that follows it. */
const limits = {
  'Choose another cell': [(t) => t.file.do({ kind: 'pick', at: '2:5' }), 'FormulaBar 1, Keys 1, ReaderCell 2, picture 1'],
  'Choose the same cell again': [(t) => t.file.do({ kind: 'pick', at: '2:5' }), 'nothing'],
  'Type a letter': [(t) => press(t.grid(), '7'), 'FormulaBar 1, picture 1'],
  'Press Enter': [(t) => press(t.grid(), 'Enter'), 'FormulaBar 1, ReaderCell 1, picture 1'],
  'The server accepts it': [(t) => t.file.answered('accepted', 1, 1, new Map([['2:5', '7']])), 'nothing'],
  'Someone changes a cell that you can see': [(t) => t.file.receive(2, new Map([['3:4', 'x']])), 'ReaderCell 1, picture 1'],
  'Someone changes the first row below what you can see': [(t) => t.file.receive(3, new Map([['3:30', 'x']])), 'nothing'],
  'Someone changes 5,000 cells that you cannot see': [(t) => { const many = new Map(Array.from({ length: 5000 }, (_, i) => [`${i % 10}:${40 + Math.floor(i / 10)}`, String(i)])); if (many.size !== 5000) throw new Error('not 5,000 cells'); t.file.receive(4, many) }, 'nothing'],
  'Scroll for 60 frames': [(t) => { for (let i = 1; i <= 60; i++) { t.view.scroll(i * 1.5); t.screen.next() } }, 'picture 60'],
  'Come to rest after that, at most in one frame': [(t) => { let most = []; for (let i = 0; i < 24; i++) { const parts = {}, before = { ...counts }; flushSync(() => t.screen.next()); for (const k of Object.keys(counts)) parts[k] = counts[k] - (before[k] ?? 0); if ((parts.ReaderCell ?? 0) > (most.ReaderCell ?? 0)) most = parts } for (const k of Object.keys(counts)) delete counts[k]; Object.assign(counts, most) }, 'ReaderCell 50, ReaderRow 5', 2000],
}
const measure = async (rows, change) => { const t = await start({ rows, change }), found = {}; for (const [name, [go, , most = 60]] of Object.entries(limits)) { found[name] = doing(t, () => go(t)); if (asked > most) found[name] += `, asked ${asked} times` } found.open = line(t.opened); t.close(); return found }

const small = await measure(1000), large = await measure(1_000_000)
console.log('Renders and pictures for each thing a person does')
for (const [name, [, limit]] of Object.entries(limits)) test(within(small[name], limit), `${name}: at most ${limit}`, `it was ${small[name]}`)
test(JSON.stringify(small) === JSON.stringify(large), 'A file with 1,000,000 rows costs exactly as much as one with 1,000')

console.log('\nA number that the server refuses')
/** The whole life of one refused number. What is on the screen is compared with what the server has, after each step. */
async function refuse(change) {
  const t = await start({ change }), see = () => ({ cell: t.file.cell('0:0'), bar: t.find('output').textContent, reader: t.find('td').textContent, question: t.find('dialog')?.open === true }), is = []
  flushSync(() => t.file.receive(1, new Map([['0:0', '10']]))); is.push(see())
  flushSync(() => press(t.grid(), '7')); flushSync(() => press(t.grid(), 'Enter')); is.push(see())
  flushSync(() => press(t.grid(), '3')); flushSync(() => t.file.answered('refused', 1, 1, new Map())); is.push(see())           // it comes while the next number is being typed
  flushSync(() => press(t.grid(), 'Escape')); is.push(see())
  const keptText = t.find('dialog')?.textContent.includes('"7"'); flushSync(() => dispatch(t.find('button'), 'click')); is.push(see()); t.close()
  return { is: is.map((s) => `${s.cell} ${s.bar} ${s.reader}${s.question ? ' asked' : ''}`).join(' | '), keptText }
}
const right = '10 10 10 | 7 7 7 | 10 3 10 | 10 10 10 asked | 10 10 10', ours = await refuse()
test(ours.is === right && ours.keptText, 'The old number is back everywhere, the refused text is kept in a question, and typing is not interrupted', JSON.stringify(ours))

console.log('\nNothing left behind, and nothing out of date')
for (const strict of [false, true]) {
  const t = await start({ strict }), { random } = randomFrom(3); let wrong = 0, l = ledger('0:0'), version = 0; const past = [], tell = (go) => { past.push(go); go() }; const saved = new Map(), say = (e) => { l = record(l, e); t.file.do(e) }
  const look = () => { const top = Math.floor(t.view.top()), truth = (at) => waiting(l).findLast((w) => w.at === at)?.text ?? saved.get(at) ?? '', mine = field(l)
    return all(t.box, 'tr').every((r, i) => r.childNodes.every((cell, c) => cell.textContent === truth(`${c}:${top + i}`) && cell.attributes['aria-selected'] === String(l.at === `${c}:${top + i}`))) && t.find('output').textContent === (mine?.text ?? truth(l.at)) && (t.find('dialog')?.open === true) === !!askedIn(l) && (!askedIn(l) || t.find('dialog').textContent.includes(`"${askedIn(l).text}"`)) }
  for (let i = 0; i < 1500; i++) {
    flushSync(() => { const at = `${random(10)}:${random(60)}`, key = (k) => { l = record(l, k === 'Enter' ? { kind: 'enter' } : k === 'Escape' ? { kind: 'escape' } : { kind: 'key', letter: k }); press(t.grid(), k) }, id = waiting(l)[0]?.id ?? 0
      switch (random(11)) { case 9: past.splice(random(past.length || 1), 1)[0]?.(); break; case 0: say({ kind: 'pick', at }); break; case 1: case 2: key(String(random(10))); break; case 3: key('Enter'); break; case 4: key('Escape'); break
        case 5: { const at_ = random(2) ? at : l.at; const v = ++version; saved.set(at_, `n${i}`); tell(() => t.file.receive(v, new Map([[at_, `n${i}`]]))); break } case 6: t.view.scroll(random(40)); t.screen.settle = true; break
        case 7: { const good = random(2) === 0, text = waiting(l)[0]; const is = good && text && l.online, v = is ? ++version : version; if (is) saved.set(text.at, text.text); l = record(l, { kind: good ? 'accepted' : 'refused', id }); tell(() => t.file.answered(good ? 'accepted' : 'refused', id, v, is ? new Map([[text.at, text.text]]) : new Map())); break }
        case 8: if (askedIn(l)) say({ kind: random(2) ? 'leave' : 'putIn', id: askedIn(l).id, at: l.at }); break
        default: say({ kind: ['theyHold', 'theyLetGo', 'held', 'offline', 'online'][random(5)], at: random(2) ? at : l.at }) } })
    if (t.screen.settle) { settle(t.screen); t.screen.settle = false }
    if (!look()) wrong++
  }
  test(wrong === 0, `After each of 1,500 random events the screen shows what the ledger says${strict ? ', with React running everything twice' : ''}`, `${wrong} times it did not`)
  settle(t.screen); const before = t.screen.painted; for (let i = 0; i < 20; i++) t.view.scroll(i + 1); t.screen.next(); test(t.screen.painted === before + 1, 'Twenty changes in one frame are drawn once', t.screen.painted - before)
  settle(t.screen); test(t.screen.waiting() === 0, 'When nothing happens, no frame is asked for')
  t.close(); test(t.file.following() === 0 && live.observers === 0, 'After closing, nothing follows the file and nothing watches the page', `${t.file.following()} followers, ${live.observers} observers`)
}

console.log('\nTwo views of one file, and a screen that is replaced')
{ const t = await start(), other = makeScreen(), second = new t.View('two', t.file, other, 30); t.view.scroll(0)
  flushSync(() => t.root.render(t.show(t.view, second))); settle(t.screen); settle(other); const a = t.screen.painted, b = other.painted
  flushSync(() => t.file.receive(1, new Map([['0:0', 'both']]))); t.screen.next(); other.next(); test(t.screen.painted === a + 1 && other.painted === b + 1, 'A change that both show is drawn once in each, by its own screen')
  second.scroll(500); other.next(); flushSync(() => t.file.receive(2, new Map([['0:0', 'one']]))); t.screen.next(); const c = other.painted; other.next(); test(other.painted === c && t.view.top() === 0, 'Each has its own place. A change that only one shows is drawn in that one')
  flushSync(() => t.root.render(t.show(second))); const d = t.screen.painted; flushSync(() => t.file.receive(3, new Map([['0:500', 'x']]))); t.screen.next(); other.next(); test(t.screen.painted === d && other.painted === c + 1, 'When one is closed, the other goes on')
  const third = new t.View('three', t.file, makeScreen(), 30); flushSync(() => t.root.render(t.show(third))); settle(third.screen); test(third.screen.painted === 1, 'A new screen draws with its own drawing code'); t.close(); test(t.file.following() === 0, 'And nothing is left') }
{ const t = await start(); t.close(); const box = doc.createElement('div'), root = createRoot(box, { onUncaughtError() {} }), Breaks = () => { throw new Error('stopped half way') }, before = t.file.following()
  try { flushSync(() => root.render(h(React.Fragment, null, h(t.Workspace, { view: t.view }), h(Breaks)))) } catch { /* React may throw it on, and either is fine here */ } test(t.file.following() === before && live.observers === 0, 'Drawing that is stopped half way leaves nothing behind', `${t.file.following()} followers`) }

console.log('\nMistakes made on purpose')
const swap = (file, a, b) => (code, name) => { if (name !== file) return code; if (!code.includes(a)) throw new Error(`Nothing to change: ${a}`); return code.replace(a, b) }
const mistakes = {
  'Each cell follows the whole editor': swap('grid.tsx', 'chosen = (0, hooks_ts_1.useIsChosen)(view.file, id)', 'chosen = (0, hooks_ts_1.useDoing)(view.file).at === id'),
  'The copy for screen readers does not wait for a rest': swap('view.ts', 'this.#still = 0;', 'this.#still = 99;'),
  'The whole copy follows in one frame': swap('view.ts', 'rowsAtOnce = 5', 'rowsAtOnce = 99'),
  'Every change tells everyone': swap('file.ts', 'for (const part of parts)', 'for (const part of [...this.#followers.keys()])'),
  'A change that nobody sees is drawn': swap('view.ts', 'if (this.shows(changed))', 'if (true)'),
}
for (const [name, change] of Object.entries(mistakes)) { const found = await measure(1000, change), off = Object.keys(limits).filter((k) => !within(found[k], limits[k][1])); test(off.length > 0, `${name}: noticed at "${off[0]}", ${found[off[0]]}`) }
const kept = await refuse(swap('file.ts', 'this.#waiting = waiting;', 'for (const [id, text] of waiting) this.#saved.set(id, text); this.#waiting = waiting;')); test(kept.is !== right, `A number is written down before the server has it: noticed, ${kept.is}`)
{ const old = async (change) => { const t = await start({ change }); t.file.receive(5, new Map([['0:0', 'new']])); t.file.answered('accepted', 1, 4, new Map([['0:0', 'old']])); const is = t.file.cell('0:0'); t.close(); return is }; test(await old() === 'new' && await old(swap('file.ts', 'version < this.#seen', 'false')) === 'old', 'An answer that comes late puts the old number back: noticed, and ours does not') }
const hidden = await refuse(swap('view.ts', 'box.showModal();', '')); test(hidden.is !== right, 'The question is made and never opened: noticed')
{ const t = await start({ change: swap('view.ts', 'size.disconnect(); ', '') }); t.close(); test(live.observers === 1, 'An observer is never stopped: noticed, one is left'); live.observers = 0 }
console.log(`\n${problems} problems`); process.exitCode = problems ? 1 : 0
