// Types cannot show that an undo works. This runs the edits on a tiny sheet held in memory, and undoes them.
import { Result, Schema } from 'effect'
const core = await import('./src/core.ts'), { sheet, insertRows, deleteRows, restoreRows, RowId, ColumnId } = await import('./src/sheet.ts'), { makeChart, changeChart, readChart, writeChart, setText, TextBoxId } = await import('./src/draw.ts'), { writePart } = await import('./src/ooxml.ts')

const read = Schema.decodeUnknownSync
const A = read(ColumnId)('c_a'), id = (n) => read(RowId)(`r_${n}`), number = (n) => ({ kind: 'number', number: read(core.Amount)(n) })
function memory(values) {
  let rows = values.map((v, i) => ({ row: id(i + 1), value: number(v) }))
  // The last line of defence. A missing row stops the save, and never means "the last one".
  const at = (row) => { const i = rows.findIndex((r) => r.row === row); if (i < 0) throw new Error(`No row ${row}`); return i }
  return {
    kind: 'sheet', get rowCount() { return rows.length }, unknownParts: [],
    has: (row) => rows.some((r) => r.row === row),
    cell: (row) => rows.find((r) => r.row === row)?.value ?? { kind: 'empty' }, result() {}, rowAt: (p) => rows[p - 1]?.row,
    rowBefore(row) { const i = at(row); return i > 0 ? core.placeOf(rows[i - 1].row) : 'start' },
    setCell(row, _c, value) { const r = rows[at(row)], old = r.value; r.value = value; return old },
    insertRows(before, added) { rows.splice(at(before), 0, ...added.map((row) => ({ row, value: { kind: 'empty' } }))) },
    removeRows(gone) { return gone.map((row) => { const i = at(row), after = rows[i - 1]?.row ?? 'start', [r] = rows.splice(i, 1); return { row, after, cells: [{ column: A, value: r.value }] } }) },
    putBack(list) { for (const r of [...list].reverse()) rows.splice(r.after === 'start' ? 0 : at(r.after) + 1, 0, { row: r.row, value: r.cells[0].value }) },
    show: () => JSON.stringify(rows),
  }
}
const edits = Object.fromEntries([...sheet.edits, ...sheet.inverses].map((e) => [e.name, e]))   // only what the type lists, as the server would
let next = 100, problems = 0
const context = { ids: { next: () => `r_${next++}` }, linked: () => undefined }
const test = (name, ok) => { if (!ok) problems++; console.log(`  ${ok ? 'passes ' : 'PROBLEM'}  ${name}`) }
/** What was recorded comes back as text, as it does from the database. */
const saved = (recorded) => JSON.parse(JSON.stringify(recorded)), asSaved = (made, edit, file) => edit.confirm(file, saved(made.recorded)).run(file)
function undoes(name, edit, raw) {
  const file = memory([10, 20, 30, 40]), before = file.show(), made = edit.prepare(file, raw, context)
  if ('refused' in made) return test(`${name}: ${made.message}`, false)
  const undo = asSaved(made, edit, file), changed = file.show()
  const redo = edits[undo.edit].confirm(file, saved(undo.recorded)).run(file), restored = file.show()
  edits[redo.edit].confirm(file, saved(redo.recorded)).run(file)
  test(`${name}, undo, redo`, changed !== before && restored === before && file.show() === changed)
}
undoes('Insert two rows', insertRows, { before: 2, count: 2 })
undoes('Delete the first row', deleteRows, { rows: ['r_1'] })
undoes('Delete two neighbouring rows', deleteRows, { rows: ['r_2', 'r_3'] })
undoes('Delete the last row', deleteRows, { rows: ['r_4'] })
const file = memory([1, 2])
test('Deleting every row is refused', deleteRows.prepare(file, { rows: ['r_1', 'r_2'] }, context).refused === 'last_one')
test('Deleting no rows is refused', deleteRows.prepare(file, { rows: [] }, context).refused === 'invalid')
test('Inserting says which gap it touches', JSON.stringify(insertRows.prepare(file, { before: 2, count: 1 }, context).touches) === '[{"opens":["r_1","r_2"]}]')
// A method that changes something and also gives a value back looks like reading, and the compiler cannot tell. So every method is called, and the file must be the same after it.
const changesWhenRead = (file, ask) => Object.entries(ask).filter(([name, args]) => { const was = file.show(); file[name](...args); return file.show() !== was }).map(([name]) => name)
const ask = { cell: ['r_1', 'c_a'], result: ['r_1', 'c_a'], rowAt: [1], has: ['r_1'], rowBefore: ['r_2'] }
test('No method of a reader changes the file', changesWhenRead(memory([1, 2]), ask).length === 0)
test('One that does is noticed', changesWhenRead(memory([1, 2]), { ...ask, setCell: ['r_1', 'c_a', number(9)] }).join() === 'setCell')
{ const f = memory([1, 2]), taken = deleteRows.prepare(f, { rows: ['r_1'] }, context).run(f).recorded.removed, all = (x) => typeof x !== 'object' || x === null || Object.isFrozen(x) && Object.values(x).every(all)
  test('What an edit recorded cannot be changed, down to the values of the cells', taken[0].cells[0].value.number === 1 && all(taken)) }
test('Infinity and "not a number" are not amounts', [Infinity, NaN].every((n) => !Result.isSuccess(Schema.decodeUnknownResult(core.Amount)(n))))
const series = (n) => ({ name: 'x', points: Array(n).fill(1) })
test('A chart with only secondary axes is refused', makeChart([{ kind: 'bar', axes: 'secondary', series: [series(2)] }]).refused === 'no_primary_axis')
test('Series of different lengths are refused', makeChart([{ kind: 'bar', axes: 'primary', series: [series(2), series(3)] }]).refused === 'different_lengths')
/** Every undo must name an edit that the type lists. Types cannot say this, so each edit of a type runs once. An example that is refused would prove nothing, so it counts as a fault. */
const one = { deleteRows: { rows: ['r_1'] }, insertRows: { before: 2, count: 1 } }
const lost = (type) => type.edits.filter((e) => { const f = memory([10, 20, 30]), made = e.prepare(f, one[e.name], context); if ('refused' in made) return true; const needs = made.run(f).edit; return ![...type.edits, ...type.inverses].some((x) => x.name === needs) }).map((e) => e.name)
test('Every undo is something that the type lists', lost(sheet).length === 0)
test('A field that an edit does not know is refused, and not dropped in silence', sheet.edits.every((e) => e.prepare(memory([10, 20, 30]), { ...one[e.name], colour: 'red' }, context).refused === 'invalid'))
test('A type that forgets one is noticed', lost({ edits: sheet.edits, inverses: [] }).join() === 'deleteRows')
for (const [name, rows] of [['a row that never existed', ['r_404']], ['the same row twice', ['r_1', 'r_1']], ['a row that exists and one that does not', ['r_1', 'r_404']]]) { const f = memory([10, 20, 30]), was = f.show(); test(`Deleting ${name} is refused, and nothing changes`, 'refused' in deleteRows.prepare(f, { rows }, context) && f.show() === was) }
// Random people, random moments: rows that are gone, named twice or put back twice, and an undo of any earlier change, not only the last.
{ let seed = 5, done = 0, undone = 0, refused = 0, bad = 0; const random = (n) => { seed = (seed * 1103515245 + 12345) % 2147483648; return Math.floor(seed / 65536) % n }
  for (let chain = 0; chain < 400; chain++) {
    const f = memory([1, 2, 3, 4, 5]), steps = [], ever = ['r_1', 'r_2', 'r_3', 'r_4', 'r_5', 'r_404']
    for (let i = 0; i < 30; i++) {
      const was = f.show(), kind = random(3), some = () => ever[random(ever.length)], step = steps[random(steps.length)]
      const edit = kind === 0 ? edits.insertRows : kind === 1 || !step ? edits.deleteRows : edits[step.edit]
      const made = kind === 2 && step ? edit.confirm(f, JSON.parse(JSON.stringify(step.recorded))) : edit.prepare(f, kind === 0 ? { before: 1 + random(8), count: 1 + random(2) } : { rows: Array.from({ length: 1 + random(2) }, some) }, context)
      if ('refused' in made) { refused++; if (f.show() !== was) bad++; continue }
      let undo; try { undo = asSaved(made, edit, f); if ('refused' in undo) throw 0 } catch { bad++; break }
      const changed = f.show(); steps.push(undo); kind === 2 ? undone++ : done++; for (const r of JSON.parse(changed)) if (!ever.includes(r.row)) ever.push(r.row)
      const ids = JSON.parse(changed).map((r) => r.row); if (new Set(ids).size !== ids.length || ids.length === 0) bad++
      const back = edits[undo.edit].confirm(f, saved(undo.recorded)); if ('refused' in back) bad++; else { const again = back.run(f); if (f.show() !== was) bad++; edits[again.edit].confirm(f, saved(again.recorded)).run(f); if (f.show() !== changed) bad++ }
    }
  }
  test(`Random chains: ${done} edits, ${undone} undos of any earlier change, ${refused} refused. Each can be undone exactly, and no row is lost or doubled`, bad === 0 && undone > 300) }
const written = (chart) => writePart(writeChart(chart))[1], idx = (text) => [...text.matchAll(/<c:idx>(\d+)/g)].map((m) => Number(m[1])).join()
{ const points = [1, 2], series = [{ name: 'x', points }], group = { kind: 'bar', axes: 'primary', series }, chart = makeChart([group]), was = written(chart); group.axes = 'secondary'; points.push(99); series.length = 0
  test('Changing the list that a chart was made from does not change the chart', written(chart) === was && readChart(chart).plan.groups[0].series[0].points.length === 2)
  const got = readChart(chart).plan; got.groups[0].axes = 'secondary'; got.groups.length = 0; chart.plan = { kind: 'pie' }; chart.read = () => 0; test('Neither does changing what you read from it', written(chart) === was)
  const part = writeChart(chart), good = writePart(part)[1]; part.write = () => ['xl/workbook.xml', 'broken']; test('A finished part is written as it was checked, whatever someone hangs on it', writePart(part)[1] === good && writePart(part)[0] === 'xl/charts/chart1.xml') }
{ const s = (name, number) => ({ name, points: [1], ...(number === undefined ? {} : { number }) }), group = (...series) => [{ kind: 'bar', axes: 'primary', series }], first = makeChart(group(s('a'), s('b'))), other = changeChart(first, group(s('b', 1), s('a', 0), s('c'))), fewer = changeChart(other, group(s('a', 0), s('b', 1)))
  test('New series get numbers of their own, and old ones keep theirs when the order changes', idx(written(first)) === '0,1' && idx(written(other)) === '1,0,2')
  test('The number of a series that was taken out is not given to a new one', idx(written(changeChart(fewer, group(s('a', 0), s('b', 1), s('new'))))) === '0,1,3')
  test('A number that the chart never gave out is refused', changeChart(first, group(s('a', 7))).refused === 'unknown_number')
  test('Two series with one number are refused', changeChart(first, group(s('a', 1), s('b', 1))).refused === 'same_number') }
{ const rows = ['r_1', 'r_2'], undo = core.undoWith(deleteRows, { rows }); rows.pop(); test('An undo keeps what was recorded, also when the list it was made from changes', undo.recorded.rows.length === 2 && Object.isFrozen(undo.recorded) && Object.isFrozen(undo.recorded.rows)) }
// Checks that only `resolve` makes are forgotten when an edit comes back as an undo. So every reason to say no is asked again.
{ const box = read(TextBoxId)('t_1'), slide = (texts) => ({ textOf: (id) => texts[id], setText(id, text) { const old = texts[id]; texts[id] = text; return old } }), texts = { t_1: 'old' }, made = setText.prepare(slide(texts), { box, text: 'new' }, context)
  const undo = made.run(slide(texts)); delete texts.t_1; test('An undo is refused when the text box has gone', setText.confirm(slide(texts), undo.recorded).refused === 'deleted' && made.run(slide(texts)).refused === 'deleted' && !('t_1' in texts)) }
{ const f = memory([1, 2]), made = deleteRows.prepare(f, { rows: ['r_1'] }, context); deleteRows.prepare(f, { rows: ['r_2'] }, context).run(f); const was = f.show()
  test('An edit that was fine a moment ago is checked again when it runs', made.run(f).refused === 'last_one' && f.show() === was)
  test('Nothing can be applied without its checks', !('apply' in deleteRows) && !('apply' in restoreRows) && sheet.edits.every((e) => !('apply' in e)))
  test('A damaged record is refused', [{}, { rows: ['C14'] }, { rows: 'r_1' }, null].every((r) => deleteRows.confirm(f, r).refused === 'invalid')) }
console.log(`\n${problems} problems`)
process.exitCode = problems ? 1 : 0
