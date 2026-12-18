// node experiments/front-end/states.mjs          every state, with letters that say where in the text they belong: 'x', then 'y'
// node experiments/front-end/states.mjs full     the same, with letters that also say in which cell they were typed. Takes four minutes
// Tries every event in every state that a small editor can reach, so it needs no luck. After each step the editor must agree with a ledger that was written apart from it.
// Then it tries wrong versions, to show that each mistake is found.
import { hash } from 'node:crypto'
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { problems as compile } from '../core-types/compiler.mjs'
import { load } from './load.mjs'
import { asked, field, ledger, record, waiting } from './ledger.mjs'
const { start, step, focus } = await load('states.ts')
const cells = ['a', 'b'], longest = 2, most = 2, unknown = 99
const full = process.argv[2] === 'full', letter = (l) => { const n = field(l)?.text.length ?? 0; return full ? `${l.at}${n / 2 + 1}` : 'xyz'[n] }, size = full ? 2 : 1
const events = (l) => [...cells.flatMap((at) => ['pick', 'held', 'theyHold', 'theyLetGo', 'theyDelete'].map((kind) => ({ kind, at }))), { kind: 'key', letter: letter(l) }, ...['erase', 'enter', 'escape', 'offline', 'online'].map((kind) => ({ kind })),
  ...[...waiting(l).map((t) => t.id), unknown].flatMap((id) => ['accepted', 'refused'].map((kind) => ({ kind, id }))), ...[asked(l)?.id ?? unknown].flatMap((id) => [{ kind: 'leave', id }, ...cells.map((at) => ({ kind: 'putIn', id, at }))])]
const texts = (list) => list.map(({ id, at, text, why }) => ({ id, at, text, why }))
const said = (l) => JSON.stringify({ at: l.at, field: field(l) && { at: field(l).at, text: field(l).text, mine: field(l).mine }, waiting: texts(waiting(l)), questions: texts(l.texts.filter((t) => t.where === 'question')), online: l.online, others: [...l.others].sort(), gone: [...l.gone].sort() })
const shown = (s) => JSON.stringify({ at: s.doing.at, field: s.doing.kind === 'typing' ? { at: s.doing.at, text: s.doing.text, mine: s.doing.hold === 'mine' } : undefined, waiting: texts(s.sending), questions: texts(s.questions), online: s.online, others: s.others, gone: s.gone })
const promises = {
  'Every text is where the ledger says: the same letters, in the same cell, waiting in the same order': (_a, _e, b, l) => shown(b) === said(l),
  'Nobody types into a cell that another person has, or that is gone': (_a, _e, b) => b.doing.kind !== 'typing' || !b.others.includes(b.doing.at) && !b.gone.includes(b.doing.at),
  'The keyboard goes where the person is working': (_a, _e, b, l) => focus(b) === (field(l) ? 'field' : asked(l) ? 'question' : 'grid'),
  'An event that changes nothing gives back the same state': (a, _e, b) => JSON.stringify(a) !== JSON.stringify(b) || a === b,
}
/** Two states are the same if only the numbers of their texts differ. Otherwise there would be no end to them. */
function smaller(s, l) {
  const ids = [...new Set([...s.sending, ...s.questions, ...l.texts].map((t) => t.id).filter((id) => id !== undefined))].sort((x, y) => x - y), to = (t) => t.id === undefined ? t : { ...t, id: ids.indexOf(t.id) + 1 }
  return [{ ...s, sending: s.sending.map(to), questions: s.questions.map(to), made: ids.length }, { ...l, texts: l.texts.map(to), count: ids.length }]
}
/** Pairs of numbers, packed. There are tens of millions of steps, and a list of lists would not fit in memory. */
class Steps { #size = 0; #from = new Int32Array(1 << 16); #to = new Int32Array(1 << 16)
  add(from, to) { if (this.#size === this.#from.length) for (const k of ['from', 'to']) { const old = k === 'from' ? this.#from : this.#to, more = new Int32Array(old.length * 2); more.set(old); if (k === 'from') this.#from = more; else this.#to = more } this.#from[this.#size] = from; this.#to[this.#size++] = to }
  /** For each state, the states that lead to it. */
  into(count) { const begins = new Int32Array(count + 1), list = new Int32Array(this.#size); for (let i = 0; i < this.#size; i++) begins[this.#to[i] + 1]++; for (let i = 0; i < count; i++) begins[i + 1] += begins[i]; const at = begins.slice(); for (let i = 0; i < this.#size; i++) list[at[this.#to[i]]++] = this.#from[i]; return (k) => list.subarray(begins[k], begins[k + 1]) } }
export function explore(next, stopAtFirst = false) {
  // A state that has been seen is remembered by its fingerprint, and by the step that first led to it. Only states that still have to be tried are kept whole.
  const mark = (pair) => hash('sha256', JSON.stringify(pair), 'base64'), first = [start('a'), ledger('a')], seen = new Map([[mark(first), 0]]), came = [undefined], calm = [0], steps = new Steps(), queue = [first], broken = new Map(); let tried = 0
  const path = (from, last) => { const all = [last]; for (let k = from; came[k]; k = came[k][0]) all.unshift(came[k][1]); return all }
  for (let from = 0; from < queue.length; from++) { const [a, la] = queue[from]; queue[from] = undefined
    for (const e of events(la)) { let b; tried++
      const what = [e.kind, e.at, e.letter, e.id].filter((x) => x !== undefined).join(' '), lb = record(la, e)
      try { b = next(a, e) } catch (error) { broken.set(`Throws: ${error.message}`, path(from, what)); continue }
      let good = true; for (const [name, holds] of Object.entries(promises)) if (!holds(a, e, b, lb)) { good = false; if (!broken.has(name)) broken.set(name, path(from, what)) }
      if (!good && stopAtFirst) return { broken }
      if (!good) continue                                                                                          // after a disagreement the two say nothing about each other
      if ((field(lb)?.text.length ?? 0) > longest * size || lb.texts.filter((t) => t.where !== 'field').length > most) continue    // the edge of the small world
      const small = smaller(b, lb), k = mark(small); let to = seen.get(k)
      if (to === undefined) { to = queue.length; seen.set(k, to); came.push([from, what]); queue.push(small); if (!small[1].texts.length) calm.push(to) }
      steps.add(from, to)
    } }
  // Can the person always finish? Walk backwards from every calm state.
  const into = steps.into(queue.length), fine = new Uint8Array(queue.length); for (const k of calm) fine[k] = 1
  for (const k of calm) for (const p of into(k)) if (!fine[p]) { fine[p] = 1; calm.push(p) }
  const stuck = fine.indexOf(0); if (stuck > 0) broken.set('From every state the person can finish', path(...came[stuck]))
  return { states: queue.length, tried, broken }
}
/** A planted mistake stays quiet where it changes nothing. Otherwise it would be found for that, and not for what is wrong with it. */
const on = (kind, how) => (s, e) => { if (e.kind !== kind) return step(s, e); const n = how(s, e); return JSON.stringify(n) === JSON.stringify(s) ? s : n }, queued = (s, n) => n.sending.length > s.sending.length
const wrong = {
  'Clicking another cell drops what was typed': on('pick', (s, e) => s.doing.kind === 'typing' ? { ...s, doing: { kind: 'looking', at: e.at } } : step(s, e)),
  'Someone deletes the row, and the text goes with it': on('theyDelete', (s, e) => ({ ...step(s, e), questions: s.questions })),
  'The server refuses, and nobody is told': on('refused', (s, e) => ({ ...s, sending: s.sending.filter((w) => w.id !== e.id) })),
  'A refusal that arrives while typing is ignored': on('refused', (s, e) => s.doing.kind === 'typing' ? s : step(s, e)),
  'An answer is taken for the first text that waits': on('accepted', (s) => s.online && s.sending.length ? { ...s, sending: s.sending.slice(1) } : s),
  'A locked cell can be typed in': on('key', (s, e) => step({ ...s, others: [] }, e)),
  'No letter is taken at all': on('key', (s) => s),
  'Letters are lost while any other cell is locked': on('key', (s, e) => s.doing.kind === 'typing' && s.others.length ? s : step(s, e)),
  'Only the first letter is kept': on('key', (s, e) => s.doing.kind === 'typing' ? s : step(s, e)),
  'Backspace does nothing': on('erase', (s) => s),
  'Choosing the same cell again counts as a change': (s, e) => { const n = step(s, e); return e.kind === 'pick' && n === s ? { ...s } : n },
  'The text is saved in the wrong cell': on('pick', (s, e) => { const n = step(s, e); return queued(s, n) ? { ...n, sending: [...s.sending, { ...n.sending.at(-1), at: e.at }] } : n }),
  'The newest text is sent first': on('enter', (s, e) => { const n = step(s, e); return queued(s, n) ? { ...n, sending: [n.sending.at(-1), ...s.sending] } : n }),
  'Nobody else has it, so it must be ours': on('key', (s, e) => { const n = step(s, e); return n.doing.kind === 'typing' ? { ...n, doing: { ...n.doing, hold: 'mine' } } : n }),
  'The cell still counts as ours after the line was cut': on('offline', (s) => ({ ...s, online: false })),
  'A question cannot be closed': on('leave', (s) => s),
}
let problems = 0
const src = (f) => join(import.meta.dirname, 'src', f), strict = compile(Object.fromEntries(['states.ts', 'file.ts', 'view.ts'].map((f) => [src(f), readFileSync(src(f), 'utf8')])), { lib: ['es2025', 'dom', 'dom.iterable'] })
console.log(`The compiler, with every option on: ${strict.length} complaints`); if (strict.length) { problems++; console.log(strict.slice(0, 10)) }
const ours = explore(step)
console.log(`${ours.states} states, ${ours.tried} steps tried: every event in every state. Broken promises: ${ours.broken.size}`)
for (const [name, path] of ours.broken) { problems++; console.log(`  PROBLEM  ${name}\n           ${path.join(', ')}`) }
for (const [name, next] of Object.entries(wrong)) { const { broken } = explore(next, true), [first] = broken; if (!first) problems++; console.log(`  ${first ? 'found   ' : 'PROBLEM '} ${name}${first ? `\n             ${first[1].join(', ')}` : ''}`) }
console.log(`${Object.keys(wrong).length} planted mistakes, ${problems} problems`); process.exitCode = problems ? 1 : 0
