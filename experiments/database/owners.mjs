// node experiments/database/owners.mjs
// Each open file lives in the memory of one server, which also keeps the locks. An undo covers several files on several servers.
// This plays every possible order of events, with servers that stop and messages that come twice, and checks the promises after each one.
// The request that is undone changed files 0 and 1, and may still have one call on its way, to file 2. In file 1 Tom types with a lock, and another agent saves without one.
const FILES = [0, 1, 2]
/** What the database holds is certain. Everything in `mem` is gone when that server stops. `by` says that the request changed this file. */
const start = { db: FILES.map((f) => ({ rev: 1, value: f < 2 ? 'R' : '-', by: f < 2, number: 1 })), closed: false, mem: FILES.map((f) => ({ rev: 1, value: f < 2 ? 'R' : '-', number: 1, lock: false, held: false })),
  undo: { step: 'start', files: [], known: {} }, notes: [], call: 'idle', tom: 'idle', agent: 'idle', stops: 1, again: 1, ended: 'no', broken: '' }
/** One transaction. A server may save only with its own number, and only on top of the newest revision. */
const save = (s, f, number, rev, value) => { const d = s.db[f]; if (d.number !== number || d.rev !== rev) return false; d.value = value; d.rev++; return true }
/** A server that has waited too long for news raises its own number, and reads the file again. From then on an undo that is still on its way cannot save. */
const letGo = (s, f, how) => { const m = s.mem[f]; if (how.raises) s.db[f].number++; Object.assign(m, { held: false }, how.reads ? { rev: s.db[f].rev, value: s.db[f].value, number: s.db[f].number } : {}) }

/** Everything that can happen next. */
function* next(s, how) {
  const go = (what, change) => { const n = structuredClone(s); change(n); return [what, n] }, u = s.undo, m1 = s.mem[1]
  const giveUp = (n, why) => { n.ended = why; n.undo.step = 'over'; for (const f of n.undo.files) if (n.mem[f].held && n.mem[f].number === n.undo.known[f]?.[0]) n.mem[f].held = false }
  // ---- the undo: close the request, hold each of its files in order, save everything at once, tell each server
  const list = (n) => { n.undo.files = FILES.filter((f) => n.db[f].by) }
  if (u.step === 'start') yield how.closesFirst ? go('close the request and list its files', (n) => { n.closed = true; list(n); n.undo.step = 'hold' }) : go('list its files', (n) => { list(n); n.undo.step = 'hold' })
  if (u.step === 'hold') {
    const f = u.files.find((x) => !(x in u.known)), m = s.mem[f]
    if (f === undefined) yield go('save the undo', (n) => {
      n.closed = true; const all = u.files
      if (how.compares && FILES.filter((x) => n.db[x].by).join() !== all.join()) return giveUp(n, 'to review')
      if (!all.every((x) => n.db[x].value === 'R' && (!(x in u.known) || n.db[x].number === u.known[x][0] && n.db[x].rev === u.known[x][1]))) return giveUp(n, 'to review')
      for (const x of all) { if (n.mem[x].lock) n.broken ||= 'the undo changed a cell that somebody had locked'; n.db[x].value = '0'; n.db[x].rev++; n.notes.push({ f: x, number: n.db[x].number, rev: n.db[x].rev, twice: true }) }
      n.ended = 'undone'; n.undo.step = 'over' })
    else if (how.oneByOne) yield go(`undo file ${f}`, (n) => { if (save(n, f, n.mem[f].number, n.mem[f].rev, '0')) Object.assign(n.mem[f], { rev: n.mem[f].rev + 1, value: '0' }); n.undo.known[f] = [1, 1]; if (f === u.files.at(-1)) { n.undo.step = 'over'; n.ended = 'undone' } })
    else if (how.asks && m.lock) yield go('the undo finds a lock', (n) => giveUp(n, 'to review'))
    else if (!(f === 1 && s.agent === 'saving') && !(f === 2 && s.call === 'sent')) yield go(`hold file ${f}`, (n) => { if (how.asks) n.mem[f].held = true; n.undo.known[f] = [m.number, m.rev] })
  }
  // ---- what each server is told afterwards. It can arrive in any order, late, or twice
  for (const [i, t] of s.notes.entries()) yield go(`file ${t.f} hears of revision ${t.rev}`, (n) => { const m = n.mem[t.f]
    if (m.number === t.number && (!how.compareNews || t.rev > m.rev)) Object.assign(m, { held: false, rev: t.rev, value: '0' })
    if (t.twice) n.notes[i].twice = false; else n.notes.splice(i, 1) })
  // ---- the server that does the undo stops. Later the person presses undo again
  if (s.stops && u.step === 'hold') yield go('the undo\'s server stops', (n) => { n.stops--; n.undo.step = 'over'; n.ended = 'stopped' })
  if (s.again && s.ended === 'stopped' && u.files.every((f) => !s.mem[f].held)) yield go('undo is pressed again', (n) => { n.again--; n.ended = 'no'; n.undo = { step: 'start', files: [], known: {} } })
  // ---- a server that holds a file hears nothing. It cannot know why, so this may happen at any time
  for (const f of FILES) if (s.mem[f].held) yield go(`file ${f} waits no longer`, (n) => letGo(n, f, how))
  // ---- the server of file 1 stops, with its locks. Another one opens the file
  if (s.stops) yield go('the server of file 1 stops', (n) => { n.stops--; n.db[1].number++; n.mem[1] = { rev: n.db[1].rev, value: n.db[1].value, number: n.db[1].number, lock: false, held: false }; if (n.tom === 'typing') n.tom = 'lost the lock'; if (n.agent === 'saving') n.agent = 'idle' })
  // ---- the last call of the request that is being undone
  if (s.call === 'idle' && !s.mem[2].held) yield go('the last call is sent', (n) => { n.call = 'sent' })
  if (s.call === 'sent') yield go('the last call arrives', (n) => { const m = n.mem[2]; if (!n.closed && save(n, 2, m.number, m.rev, 'R')) { n.db[2].by = true; m.rev++; m.value = 'R'; n.call = 'saved' } else n.call = 'refused' })
  // ---- Tom
  if (s.tom === 'idle' && !m1.lock && !m1.held && s.agent !== 'saving') yield go('Tom takes the lock', (n) => { n.mem[1].lock = true; n.tom = 'typing' })
  if (s.tom === 'typing') yield go('Tom saves', (n) => { if (n.mem[1].held) n.broken ||= 'a held file took a change'; const m = n.mem[1], ok = save(n, 1, m.number, m.rev, 'T'); if (ok) { m.rev++; m.value = 'T'; n.tom = 'saved' } else { n.broken ||= 'Tom had the lock, and his text was refused'; n.tom = 'refused' } m.lock = false })
  // ---- the other agent: its save is on the way to the database for a moment
  if (s.agent === 'idle' && !m1.lock && !m1.held) yield go('the agent saves', (n) => { n.agent = 'saving' })
  if (s.agent === 'saving') yield go('the agent\'s save arrives', (n) => { const m = n.mem[1]; if (save(n, 1, m.number, m.rev, 'A')) { m.rev++; m.value = 'A'; n.agent = 'saved' } else n.agent = 'refused' })
}
function wrongWith(s, quiet) {
  if (s.broken) return s.broken
  const its = FILES.filter((f) => s.db[f].by), back = its.filter((f) => s.db[f].value === '0')
  if (back.length && its.some((f) => s.db[f].value === 'R')) return 'undone in one file and not in another'
  if (!quiet) return ''
  if (s.mem.some((m) => m.held)) return 'a file stays closed for ever'
  for (const f of FILES) if (s.mem[f].rev !== s.db[f].rev || s.mem[f].value !== s.db[f].value) return `the server of file ${f} shows something that is not saved`
  return back.length && s.ended !== 'undone' ? 'undone, and the person was told that it was not' : ''
}
function explore(how) {
  const seen = new Set(), todo = [[start, []]], ends = {}; let steps = 0
  while (todo.length) {
    const [s, path] = todo.pop(), key = JSON.stringify(s); if (seen.has(key)) continue; seen.add(key)
    const all = [...next(s, how)], wrong = wrongWith(s, all.every(([what]) => /stops|Tom takes|the agent saves|last call is sent|pressed again/.test(what))); if (wrong) return { wrong, path, states: seen.size }
    if (!all.length) ends[`${s.ended}${s.again ? '' : ' at the second try'}`] = true
    for (const [what, n] of all) { steps++; todo.push([n, [...path, what]]) }
  }
  return { states: seen.size, steps, ends }
}
const right = { closesFirst: true, compares: true, asks: true, raises: true, reads: true, compareNews: true }
let problems = 0; const r = explore(right)
console.log(r.wrong ? `  PROBLEM  ${r.wrong}\n           ${r.path.join(', ')}` : `  passes   Every order of events: ${r.states} situations, ${r.steps} steps. It ends ${Object.keys(r.ends).sort().join(', ')}`); if (r.wrong) problems++
for (const end of ['undone', 'to review', 'undone at the second try']) if (!r.ends?.[end]) { problems++; console.log(`  PROBLEM  it never ends "${end}", so this proves little`) }
for (const [what, how] of Object.entries({ 'It lists the files before it closes the request': { ...right, closesFirst: false, compares: false }, 'The undo does not ask about locks': { ...right, asks: false }, 'A server that waits no longer keeps its number': { ...right, raises: false },
  'It does not read the file again': { ...right, reads: false }, 'A server believes news that is older than what it has': { ...right, compareNews: false }, 'Each file is undone by itself': { ...right, oneByOne: true } })) {
  const x = explore(how); if (!x.wrong) problems++; console.log(`  ${x.wrong ? 'noticed' : 'PROBLEM'}  ${what}: ${x.wrong ?? 'nothing was found'}`); if (x.wrong && process.argv.includes('--explain')) console.log(`           ${x.path.join(', ')}`)
}
const net = explore({ ...right, closesFirst: false }); if (net.wrong) problems++; console.log(`  ${net.wrong ? 'PROBLEM' : 'passes '}  If it did list them first, comparing the two lists before saving would still keep everything right${net.wrong ? `: ${net.wrong}` : ''}`)
console.log(`\n${problems} problems`); process.exitCode = problems ? 1 : 0
