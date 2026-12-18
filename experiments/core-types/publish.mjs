// node experiments/core-types/publish.mjs
// One small model, and a deck that shows its total. An agent changes both, for one person, while Ben edits the same model.
// This plays every order of events, and judges each save by what is really in the files, not by what the rule under test believes.
import { randomFrom } from '../random.mjs'
// Total = input x factor, with a unit. Cost = input x 3. The deck links to Total, and has a title and a note.
const total = (m) => ({ value: m.input * m.factor, unit: m.unit }), cost = (m) => ({ value: m.input * 3, unit: m.unit }), input = (m) => ({ value: m.input, unit: m.unit }), read = { total, cost, input }
const same = (a, b) => JSON.stringify(a) === JSON.stringify(b), last = (list) => list.at(-1)
/** A file is the list of its versions. Version 1 is the first. `checked` is how far the links have been compared with the model. */
const start = { model: [{ input: 100, factor: 2, unit: 'm' }], deck: [{ title: 'Plan', note: '', link: { value: 200, unit: 'm', from: 1 } }], checked: 1, seen: {}, basis: {}, agent: 'starts', looks: 0, draft: null, approved: null, published: null, undone: false, ben: [], refused: [], broken: '' }
const bens = { input: (m) => ({ ...m, input: 110 }), factor: (m) => ({ ...m, factor: 3 }), unit: (m) => ({ ...m, unit: 'bn' }), 'cell that nothing uses': (m) => ({ ...m, other: 1 }) }, harmless = ['title', 'cell that nothing uses']

// ---------------------------------------------------------------- the rules under test
const right = { marks: 'everything', renews: 'what the reply shows', together: true, linkFrom: 'the new version', compares: 'what was approved', looks: 'while saving', waits: 'says so', binds: 'what was seen when it was written' }
/** What a reply carries about a place, so that a later save can tell whether it is still the same. */
const mark = (how, s, place) => { const v = read[place](last(s.model)); return how.marks === 'the number' ? v.value : how.marks === 'the version' ? s.model.length : JSON.stringify(v) }
const look = (s, how, places) => { for (const p of places) s.seen[p] = { mark: mark(how, s, p), shown: read[p](last(s.model)) } }
const moved = (s, how, places, of = s.seen) => places.filter((p) => of[p].mark !== mark(how, s, p))
/** An edit is written at one moment and arrives at another. It carries what its author had seen when it was written, and a look that comes in between does not change that. */
const write = (s, place) => { s.basis = { [place]: { ...s.seen[place] } } }
const basis = (s, how) => how.binds === 'what was seen when it was written' ? s.basis : s.seen
/** What the deck says about its number. */
const linkSays = (s, how) => { const { link } = last(s.deck); if (s.checked < s.model.length) return how.waits === 'says so' ? 'not checked yet' : 'current'; const now = total(last(s.model)); return link.value === now.value && (how.marks === 'the number' || link.unit === now.unit) ? 'current' : 'out of date' }
/** The draft as it would be if it were saved now: the model first, then everything that follows from it. */
const propose = (s, how) => { const model = { ...last(s.model), input: 120 }; return { model, link: { ...total(model), from: how.linkFrom === 'the new version' ? s.model.length + 1 : s.model.length } } }

// ---------------------------------------------------------------- what can happen next
/** Judged by the real content: did everything that the agent relied on still look as it was last shown? */
const judge = (s, places, what, of = s.seen) => { for (const p of places) if (!same(of[p].shown, read[p](last(s.model)))) s.broken ||= `${what}, although ${p} is no longer what the agent was shown` }
function* next(s, how, alone) {
  const go = (what, change) => { const n = structuredClone(s); change(n); return [what, n] }
  if (!alone) for (const [what, change] of Object.entries(bens)) if (!s.ben.includes(what)) yield go(`Ben changes the ${what}`, (n) => { n.ben.push(what); n.model.push(change(last(n.model))) })
  if (!alone && !s.ben.includes('title')) yield go('Ben changes the title of the deck', (n) => { n.ben.push('title'); n.deck.push({ ...last(n.deck), title: 'Budget' }) })
  if (s.checked < s.model.length) yield go('the links are checked', (n) => { n.checked = n.model.length })
  // ---- one way: several saves, one after the other
  if (s.agent === 'starts') yield go('the agent reads total and cost', (n) => { look(n, how, ['total', 'cost']); n.agent = 'has read' })
  if (s.agent === 'has read') yield go('the agent saves input 120', (n) => {
    if (moved(n, how, ['total', 'cost']).length) { n.refused.push('input'); n.agent = 'over'; return }
    judge(n, ['total', 'cost'], 'input was saved'); n.model.push({ ...last(n.model), input: 120 }); n.agent = 'has saved'
    // The reply shows total, and not cost. So cost has moved, and the agent has not been told.
    const shown = how.renews === 'nothing' ? [] : how.renews === 'everything it had read' ? ['total', 'cost'] : ['total']; for (const p of shown) n.seen[p].mark = mark(how, n, p); n.seen.total.shown = total(last(n.model)) })
  if (s.agent === 'has saved' || s.agent === 'has read again') for (const p of ['total', 'cost']) yield go(`the agent writes a sentence about ${p}`, (n) => { write(n, p); n.agent = 'has written' })
  if (s.agent === 'has written' && s.looks < 1) yield go('the agent reads them again, while the sentence is on its way', (n) => { n.looks++; look(n, how, ['total', 'cost']) })
  if (s.agent === 'has written') for (const p of Object.keys(s.basis)) yield go(`the sentence about ${p} arrives`, (n) => {
    if (moved(n, how, [p], basis(n, how)).length) { n.refused.push(p); n.agent = n.looks < 1 ? 'must read' : 'over'; return }
    judge(n, [p], 'a sentence was saved', n.basis); n.deck.push({ ...last(n.deck), note: `${p} is ${n.basis[p].shown.value} ${n.basis[p].shown.unit}` }); n.agent = 'over' })
  if (s.agent === 'must read') yield go('the agent reads them again', (n) => { n.looks++; look(n, how, ['total', 'cost']); n.agent = 'has read again' })
  // ---- the other way: both files in one draft, which a person approves
  if (s.agent === 'starts') yield go('the agent reads input, and drafts both files', (n) => { look(n, how, ['input']); write(n, 'input'); n.draft = propose(n, how); n.agent = 'waits' })
  if (s.agent === 'waits' && s.looks < 1) yield go('the agent reads input again, while the draft waits', (n) => { n.looks++; look(n, how, ['input']) })
  if (s.agent === 'waits' && !s.approved) yield go('a person approves the draft', (n) => { const { value, unit } = propose(n, how).link; n.approved = { value, unit } })
  const publish = (n, part) => { const p = how.compares === 'nothing, it saves the draft as it was' ? n.draft : propose(n, how)
    if (part !== 'deck') { judge(n, ['input'], 'the draft was saved', n.basis); n.model.push({ ...last(n.model), ...(how.compares === 'nothing, it saves the draft as it was' ? { input: 120 } : p.model) }) }
    if (part !== 'model') { n.deck.push({ ...last(n.deck), link: p.link }); if (!same(n.approved, { value: p.link.value, unit: p.link.unit })) n.broken ||= 'other numbers were saved than the person approved' }
    n.published = { model: part !== 'deck' || !!n.published?.model, deck: part !== 'model' } }
  const fits = (n) => !moved(n, how, ['input'], basis(n, how)).length && (how.compares !== 'what was approved' || same(n.approved, (({ value, unit }) => ({ value, unit }))(propose(n, how).link)))
  if (s.agent === 'waits' && s.approved && how.looks !== 'while saving') yield go('the server looks whether it still fits', (n) => { if (fits(n)) n.agent = 'may save'; else { n.refused.push('draft'); n.agent = 'over' } })
  if (how.looks === 'while saving' ? s.agent === 'waits' && s.approved : s.agent === 'may save') yield go(how.together ? 'both files are saved' : 'the model is saved', (n) => { if (how.looks === 'while saving' && !fits(n)) { n.refused.push('draft'); n.agent = 'over'; return } publish(n, how.together ? 'both' : 'model'); n.agent = how.together ? 'over' : 'half' })
  if (s.agent === 'half') yield go('the deck is saved', (n) => { if (!fits({ ...n, model: n.model.slice(0, -1) })) { n.refused.push('deck'); n.agent = 'over'; return } publish(n, 'deck'); n.agent = 'over' })
  // ---- and back again, if nobody has changed either place since
  if (s.published?.deck && !s.undone) yield go('a person undoes it', (n) => { n.undone = true; const of = n.model.findIndex((m, i) => i > 0 && m.input === 120 && n.model[i - 1].input !== 120); if (n.model.slice(of).some((m) => m.input !== 120)) { n.refused.push('undo'); return }
    n.model.push({ ...last(n.model), input: n.model[of - 1].input }); n.deck.push({ ...last(n.deck), link: start.deck[0].link }) })
}
// ---------------------------------------------------------------- the promises
function wrongWith(s, how, ended, alone) {
  if (s.broken) return s.broken
  for (const d of s.deck) { const was = s.model[d.link.from - 1]; if (!was || !same(total(was), { value: d.link.value, unit: d.link.unit })) return `the deck shows ${d.link.value} ${d.link.unit}, and version ${d.link.from} of the model says ${was ? `${total(was).value} ${total(was).unit}` : 'nothing'}` }
  if (linkSays(s, how) === 'current' && !same(total(last(s.model)), (({ value, unit }) => ({ value, unit }))(last(s.deck).link))) return 'the deck calls a number current that is not'
  if (s.published && !s.published.deck && ended) return 'the model is saved and the deck is not'
  if (s.agent === 'half') return 'the model is saved, and for a moment the deck is not'
  // Safe is not enough. Someone who works alone, or beside a person who changes other things, is never sent back, except to read what the reply did not show.
  if (s.ben.every((b) => harmless.includes(b)) && s.refused.some((r) => r !== 'cost')) return `nobody changed anything that matters, and "${s.refused.find((r) => r !== 'cost')}" was refused`
  return ended && alone && s.agent !== 'over' ? 'the agent never gets to the end' : '' }
function explore(how, alone = false) {
  const seen = new Set(), queue = [[start, []]], ends = new Set(); let steps = 0
  for (const [s, path] of queue) { const key = JSON.stringify(s); if (seen.has(key)) continue; seen.add(key)
    const all = [...next(s, how, alone)], wrong = wrongWith(s, how, !all.length, alone); if (wrong) return { wrong, path, states: seen.size }
    if (s.agent === 'over') ends.add(s.published ? (s.undone && !s.refused.includes('undo') ? 'published and undone' : 'published') : last(s.deck).note ? 'note saved' : `refused: ${last(s.refused)}`)
    for (const [what, n] of all) { steps++; queue.push([n, [...path, what]]) } }
  return { states: seen.size, steps, ends }
}
let problems = 0; const test = (ok, text) => { if (!ok) problems++; console.log(`  ${ok ? 'passes ' : 'PROBLEM'}  ${text}`) }
console.log('Every order of events')
for (const [who, alone] of [['beside Ben', false], ['alone', true]]) { const r = explore(right, alone); test(!r.wrong, r.wrong ? `${who}: ${r.wrong}\n           ${r.path.join(', ')}` : `${who}: ${r.states} situations, ${r.steps} steps. It ends: ${[...r.ends].sort().join(', ')}`)
  for (const end of ['published', 'published and undone', 'note saved', ...(alone ? [] : ['refused: draft'])]) if (!r.ends?.has(end)) test(false, `it never ends "${end}", so this proves little`) }
console.log('Simpler rules, on purpose')
const weaker = { 'A mark holds only the number, and not its unit': { marks: 'the number' }, 'A mark holds the version of the file': { marks: 'the version' }, 'After its own save, the agent is taken to know everything that it had read': { renews: 'everything it had read' },
  'After its own save, the agent has to read everything again': { renews: 'nothing' }, 'The model is saved first, and then the deck': { together: false }, 'The link names the version that the draft was based on': { linkFrom: 'the old version' },
  'The draft is saved as it was, without working it out again': { compares: 'nothing, it saves the draft as it was' }, 'It is worked out again, and not compared with what was approved': { compares: 'nothing else' }, 'The server looks first, and saves a moment later': { looks: 'before saving' }, 'A link that nobody has checked yet says that it is current': { waits: 'says nothing' },
  'An edit is compared with the newest look, also one that came after it was written': { binds: 'the newest look' } }
for (const [what, change] of Object.entries(weaker)) { const how = { ...right, ...change }, beside = explore(how), r = beside.wrong ? beside : explore(how, true); test(!!r.wrong, `${what}: ${r.wrong ? `noticed. ${r.wrong}` : 'NOT noticed'}`); if (r.wrong && process.argv.includes('--explain')) console.log(`           ${r.path.join(', ')}`) }

/** Files in a group are worked out in this order: each after everything it takes a number from. If that is impossible, it names the circle. */
export function order(links) {
  const done = [], path = []
  const visit = (f) => { if (done.includes(f)) return; if (path.includes(f)) return [...path.slice(path.indexOf(f)), f]; path.push(f); for (const from of links[f]) { const circle = visit(from); if (circle) return circle } path.pop(); done.push(f) }
  for (const f of Object.keys(links).sort()) { const circle = visit(f); if (circle) return { circle } } return { order: done }
}
console.log('Which file comes first')
// Four files can be linked in 4,096 ways, and all of them are tried. Five can be linked in a million ways, so those are drawn by chance, few links as often as many.
const linked = (files, bits) => { let k = 0; return Object.fromEntries(files.map((f) => [f, files.filter((g) => g !== f && bits[k++])])) }, names4 = ['a', 'b', 'c', 'd'], names5 = [...names4, 'e'], { random } = randomFrom(7)
const groups = new Map(); for (let i = 0; i < 4096; i++) { const g = linked(names4, Array.from({ length: 12 }, (_, b) => i >> b & 1)); groups.set(JSON.stringify(g), g) }
for (let i = 0; i < 60000; i++) { const often = 1 + random(9), g = linked(names5, Array.from({ length: 20 }, () => random(10) < often)); groups.set(JSON.stringify(g), g) }
let circles = 0, bad = 0; for (const links of groups.values()) { const files = Object.keys(links), r = order(links)
  // Judged without looking at how it was found: can every file be reached by taking away files that need nothing?
  let left = files; for (let k = 0; k < files.length; k++) left = left.filter((f) => links[f].some((x) => left.includes(x)))
  if (r.circle) { circles++; if (!left.length || r.circle[0] !== last(r.circle) || r.circle.some((f, k) => k && !links[r.circle[k - 1]].includes(f))) bad++ } else if (left.length || r.order.length !== files.length || r.order.some((f, k) => links[f].some((x) => r.order.indexOf(x) >= k))) bad++ }
test(!bad && circles > 1000 && groups.size - circles > 1000, `${groups.size} different groups of 4 or 5 files. ${circles} have a circle, and each is named. The others are in an order that works`)
console.log(`\n${problems} problems`); process.exitCode = problems ? 1 : 0
