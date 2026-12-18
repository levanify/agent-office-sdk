import { shownValue } from '../../sheet/src/model/cell.ts'
import { formulaText } from '../../sheet/src/file/read-formulas.ts'
import { formatRulesMeaning } from '../../sheet/src/file/format-rules.ts'
import { inputRulesMeaning } from '../../sheet/src/file/input-rules.ts'
import { columnRuns } from '../../sheet/src/file/column-sizes.ts'
import { linksMeaning, writeMerges } from '../../sheet/src/file/links.ts'
import { wantedNames } from '../../sheet/src/file/names.ts'
import { notesOn } from '../../sheet/src/file/notes.ts'
import { pageMeaning, writeBreaks } from '../../sheet/src/file/page-setup.ts'
import { refOf } from '../../sheet/src/file/places.ts'
import { sparklinesMeaning } from '../../sheet/src/file/sparklines.ts'
import { tableMeaning } from '../../sheet/src/file/tables.ts'
import { threadsOn } from '../../sheet/src/file/threaded-comments.ts'
import { placedAnchor } from '../../sheet/src/file/write-drawings.ts'
import { writeFilter } from '../../sheet/src/file/filters.ts'

const text = (value) => JSON.stringify(value, (_, v) => (typeof v === 'object' && v !== null && !Array.isArray(v) ? Object.fromEntries(Object.entries(v).filter(([, x]) => x !== undefined).sort(([a], [b]) => (a < b ? -1 : 1))) : v))
const look = ({ fromFile: _, ...style }) => text(style)
const threads = (view) => threadsOn(view).map(({ was: _, ...t }) => ({ ...t, said: t.said.map(({ id: _id, by: _by, ...s }) => ({ ...s, when: s.when.slice(0, 19) })) })).sort((a, b) => a.row - b.row || a.column - b.column)
const parts = {
  merges: writeMerges, links: linksMeaning, inputRules: inputRulesMeaning, formatRules: (v) => [...formatRulesMeaning(v)].sort((a, b) => a.priority - b.priority), sparklines: sparklinesMeaning, tables: (v) => v.sheet.parts.tables.map((t) => tableMeaning(v, t)), columns: columnRuns, page: pageMeaning,
  rowBreaks: (v) => writeBreaks(v, 'rowBreaks', undefined), columnBreaks: (v) => writeBreaks(v, 'colBreaks', undefined), view: (v) => v.sheet.parts.view, protection: (v) => v.sheet.parts.protection, oldRules: (v) => v.sheet.parts.oldFormulaRules === true, sizes: (v) => [v.sheet.parts.standardWidth, v.sheet.parts.standardHeight], filter: (v) => (v.sheet.parts.filter === null ? null : writeFilter(v.sheet.parts.filter, v)),
  notes: (v) => notesOn(v).map(({ was: _, ...n }) => n).sort((a, b) => a.row - b.row || a.column - b.column), threads, drawings: (v) => v.sheet.parts.drawings.filter((d) => placedAnchor(d.anchor, v) !== undefined).map((d) => ({ at: placedAnchor(d.anchor, v), kind: d.kind, name: d.name, about: d.about, part: d.part })),
  repeated: (v) => [v.sheet.parts.page.repeatRows, v.sheet.parts.page.repeatColumns].map((a) => (a === undefined ? undefined : refOf(v.sheet, a))), visible: (v) => v.sheet.visibility, name: (v) => v.sheet.name,
}

export function differences(a, b) {
  const found = {}, add = (what) => { found[what] = (found[what] ?? 0) + 1 }, looks = [a, b].map((book) => book.styles.map(look))
  if (a.sheets.length !== b.sheets.length) add('sheets')
  for (const [i, sheet] of a.sheets.entries()) {
    const other = b.sheets[i]
    if (other === undefined) continue
    const va = { book: a, sheet }, vb = { book: b, sheet: other }
    for (const [name, meaning] of Object.entries(parts)) if (text(meaning(va)) !== text(meaning(vb))) add(name)
    let cells = 0, others = 0
    for (const [row, all] of sheet.filledRows) for (const [column, cell] of all) {
      const r = sheet.rows.positionOf(row), c = sheet.columns.positionOf(column)
      if (r === undefined || c === undefined) continue
      cells++
      const same = other.cell(other.rows.keyAt(r), other.columns.keyAt(c))
      if (same === undefined) { add('lost cells'); continue }
      if (text(shownValue(cell)) !== text(shownValue(same))) add('values')
      if (text(cell.rich) !== text(same.rich)) add('rich text')
      if (looks[0][cell.style] !== looks[1][same.style]) add('styles')
      if ((cell.formula === undefined) !== (same.formula === undefined)) add('formulas lost or won')
      else if (cell.formula !== undefined && (cell.formula.kind !== same.formula.kind || formulaText(cell.formula, { ...va, row: r, column: c }) !== formulaText(same.formula, { ...vb, row: r, column: c }))) add('formulas')
      if ((cell.spilledFrom === undefined) !== (same.spilledFrom === undefined)) add('spills')
    }
    for (const [row, all] of other.filledRows) if (other.rows.positionOf(row) !== undefined) others += all.size
    if (cells !== others) add('number of cells')
    for (const [row, size] of sheet.rowSizes) { const at = sheet.rows.positionOf(row), then = at === undefined ? undefined : other.rowSizes.get(other.rows.keyAt(at)); if (at !== undefined && text({ ...size, style: undefined }) !== text({ ...then, style: undefined })) add('row sizes') }
  }
  const names = [a, b].map((book) => text([...wantedNames(book).values()].map(({ key: _, ...n }) => n).sort((x, y) => (x.name + x.sheet < y.name + y.sheet ? -1 : 1))))
  if (names[0] !== names[1]) add('names')
  if (text({ ...a.calculation, random: 0, zone: 0, day: 0 }) !== text({ ...b.calculation, random: 0, zone: 0, day: 0 })) add('calculation')
  if (text(a.theme) !== text(b.theme)) add('theme')
  if (text(a.outside.map((o) => [o.number, o.name])) !== text(b.outside.map((o) => [o.number, o.name]))) add('outside books')
  if (text([...a.unknownParts].sort()) !== text([...b.unknownParts].sort())) add('unknown parts')
  return found
}
