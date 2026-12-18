import { pairLines, type LineToMatch } from '@office/core'
import { child, elementsOf, withAttributes, withChildren, type Element } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { gridOf, paragraphsIn, rowsOf } from '../model/flow.ts'
import type { BlockId } from '../model/ids.ts'
import { instead, insteadOf, lostLinks, putting, type Seat as Place } from '../model/targets.ts'
import { mapCells, mapRows, withoutRows } from '../model/table-changes.ts'
import { seatsOf, type Seat } from '../model/table-grid.ts'
import { rowsTaken } from '../model/table-steps.ts'
import { idOf, valueOf, wholeOf, withProperties } from '../model/tree.ts'
import { Carried } from './carried.ts'
import { cellDress, tableLines, tableMargin } from './cell-layers.ts'
import { sameStyle, type Comparison, type Plan, type Planned, type Where } from './comparison.ts'
import { asksFor, foundIn, mineIds, notThere, tellTwins } from './own-blocks.ts'
import { matched, textSaid, wordsOf, type Arrival, type Met, type Unit } from './matched-blocks.ts'
import { propertyChanges, trackedMarks, withChanges, type PropertyChange } from './properties.ts'

type Rows = readonly (readonly Seat[])[]
interface RowPair { readonly gave: Element; readonly came: Element; readonly old: readonly Seat[]; readonly now: readonly Seat[] }
interface CellPair { readonly old: Seat; readonly now: Seat }
const textOf = (cmp: Pick<Comparison, 'gave'>['gave'], path: string, cell: Element): string => [...paragraphsIn(elementsOf(cell))].map((p) => textSaid(cmp, path, p)).join('\n')
const rowUnits = (doc: Comparison['gave'], path: string, rows: readonly Element[], seats: Rows): readonly Unit[] => rows.map((row, i): Unit => {
  const texts = (seats[i] ?? []).map((s) => textOf(doc, path, s.cell)), id = row.attributes['w14:paraId']
  return { blocks: [row], field: undefined, line: { ...(id === undefined ? {} : { id }), print: texts.join(' | '), words: texts.flatMap(wordsOf) } }
})
const widthOf = (seats: Rows, table: Element): number => seats.reduce((most, row) => Math.max(most, (row.at(-1)?.column ?? -1) + (row.at(-1)?.wide ?? 0)), gridOf(table).length)
function columnLines(doc: Comparison['gave'], path: string, rows: Rows, count: number): readonly LineToMatch[] {
  return Array.from({ length: count }, (_, column) => {
    const texts = rows.map((row) => { const s = row.find((x) => x.column === column); return s === undefined || s.wide > 1 ? '' : textOf(doc, path, s.cell) })
    return { print: texts.join('\n'), words: texts.flatMap((t, i) => wordsOf(t).map((w) => `${i} ${w}`)) }
  })
}
interface Shape { readonly columns: readonly (number | undefined)[]; readonly cells: ReadonlyMap<RowPair, readonly CellPair[]>; readonly plain: boolean; readonly moved: boolean }
function shapeOf(cmp: Comparison, where: Where, pairs: readonly RowPair[], old: number, now: number): Shape {
  const same = old === now && pairs.every((p) => p.old.length === p.now.length && p.old.every((s, i) => s.column === p.now[i]?.column)), paired = same ? undefined : pairLines(columnLines(cmp.gave, where.gave, pairs.map((p) => p.old), old), columnLines(cmp.came, where.came, pairs.map((p) => p.now), now))
  const columns = paired === undefined || paired.moved.length > 0 ? Array.from({ length: now }, (_, i) => (i < old ? i : undefined)) : paired.oldOf, kept = new Set(columns), cells = new Map<RowPair, readonly CellPair[]>()
  let plain = true
  for (const pair of pairs) {
    const found = pair.now.flatMap((s): readonly CellPair[] => {
      const spanned = columns.slice(s.column, s.column + s.wide), first = spanned.find((c) => c !== undefined), was = first === undefined ? undefined : pair.old.find((o) => o.column <= first && first < o.column + o.wide)
      return was === undefined ? [] : [{ old: was, now: s }]
    }), once = found.filter((f, i) => found.findIndex((x) => x.old === f.old) === i)
    for (const { old: o, now: s } of once) { const left = Array.from({ length: o.wide }, (_, i) => o.column + i).filter((c) => kept.has(c)), added = columns.slice(s.column, s.column + s.wide).filter((c) => c === undefined).length; if (o.merge !== s.merge || left.length + added !== s.wide) plain = false }
    const used = new Set(once.map((x) => x.old)), placed = new Set(once.map((x) => x.now))
    if (pair.old.some((o) => !used.has(o) && Array.from({ length: o.wide }, (_, i) => o.column + i).some((c) => kept.has(c))) || pair.now.some((s) => !placed.has(s) && columns.slice(s.column, s.column + s.wide).some((c) => c !== undefined))) plain = false
    cells.set(pair, once)
  }
  return { columns, cells, plain, moved: columns.length !== old || columns.some((c, i) => c !== i) }
}
const widthsOf = (table: Element): readonly number[] => gridOf(table).map((g) => wholeOf(g.attributes['w:w']) ?? 0)
const resized = (a: readonly number[], b: readonly number[]): boolean => a.length > 0 && b.length > 0 && a.length === b.length && a.some((w, i) => Math.abs(w - (b[i] ?? 0)) > Math.max(40, w * 0.02))
const mostApart = 300
const shapeNames: ReadonlySet<string> = new Set(['w:gridSpan', 'w:vMerge', 'w:hMerge', 'w:tcW', 'w:gridBefore', 'w:gridAfter', 'w:tblW'])
const dressed: ReadonlyMap<string, 'fill' | 'vertical' | 'margin' | 'lines'> = new Map<string, 'fill' | 'vertical' | 'margin' | 'lines'>([['w:shd', 'fill'], ['w:vAlign', 'vertical'], ['w:tcMar', 'margin'], ['w:tcBorders', 'lines']])
const rounded = (_name: string, value: unknown): unknown => (typeof value === 'number' ? Math.round(value * 4 - 0.01) : value)
const alike = (a: object | string | undefined, b: object | string | undefined): boolean => JSON.stringify(a ?? null, rounded) === JSON.stringify(b ?? null, rounded)
const changesOf = (g: Element, c: Element, name: 'w:tblPr' | 'w:trPr' | 'w:tcPr', isSame: (name: string) => boolean | undefined = () => undefined, looksSame: (name: string) => boolean | undefined = () => undefined): readonly PropertyChange[] => propertyChanges(child(g, name), child(c, name), isSame, looksSame).filter((x) => !shapeNames.has(x.name))

function tableShape(cmp: Comparison, where: Where, g: Element, c: Element, shape: Shape, settings: readonly PropertyChange[], everything: boolean): Planned {
  const [id] = mineIds(cmp, [g]), rowOf = new Map([...shape.cells.keys()].flatMap((p) => mineIds(cmp, [p.gave]).map((own) => [own, p] as const))), theirs = gridOf(c)
  return { about: id ?? where.gave, apart: true, run: (making, now) => {
    const table = id === undefined ? undefined : now.find(id), carried = new Carried(cmp, making, where.came)
    if (table === undefined) return notThere
    const set = (e: Element): Element => withProperties(e, 'w:tblPr', (p) => withChanges(p, [...settings, ...(everything ? [{ name: 'w:tblW', to: child(child(c, 'w:tblPr'), 'w:tblW') }] : [])], carried.element))
    if (!everything) return { steps: insteadOf(now, [set(table)]), asks: [] }
    const rows = mapRows(table, (row) => {
      const pair = rowOf.get(idOf(row) ?? id ?? cmp.mine.body.id), cells = pair === undefined ? undefined : shape.cells.get(pair)
      if (pair === undefined || cells === undefined) return [row]
      const own = new Map(cells.flatMap((x) => mineIds(cmp, [x.old.cell]).map((its) => [its, x.now] as const))), given = new Set(mineIds(cmp, pair.old.map((s) => s.cell))), kept = new Set(own.values()), last = [...kept].at(-1), made = new Set<Seat>()
      const freshUntil = (end: number): readonly Element[] => pair.now.slice(0, end).flatMap((s) => { if (kept.has(s) || made.has(s)) return []; made.add(s); return carried.blocks([s.cell]) })
      const placed = mapCells(row, (cell) => {
        const its = idOf(cell), s = its === undefined ? undefined : own.get(its)
        if (s === undefined) return its !== undefined && given.has(its) ? [] : [cell]
        const before = freshUntil(pair.now.indexOf(s)), shaped = withProperties(cell, 'w:tcPr', (p) => ['w:tcW', 'w:gridSpan', 'w:vMerge'].reduce((next, name) => withChanges(next, [{ name, to: child(child(s.cell, 'w:tcPr'), name) }], carried.element), p))
        return [...before, shaped, ...(s === last ? freshUntil(pair.now.length) : [])]
      }), inner = withChildren(placed, [...placed.children, ...freshUntil(pair.now.length)])
      return [withProperties(inner, 'w:trPr', (p) => ['w:gridBefore', 'w:gridAfter'].reduce((next, name) => withChanges(next, [{ name, to: child(child(pair.came, 'w:trPr'), name) }], carried.element), p))]
    })
    const grid = gridOf(table), columns = theirs.map((e, j) => { const from = shape.columns[j], old = from === undefined ? undefined : grid[from]; return old === undefined ? carried.element(e) ?? e : withAttributes(old, { 'w:w': e.attributes['w:w'] }) })
    const next = set(withChildren(rows, rows.children.map((x) => (typeof x !== 'string' && x.name === 'w:tblGrid' && theirs.length > 0 ? withChildren(x, columns) : x))))
    const gone = [...shape.cells].flatMap(([pair, cells]) => { const used = new Set(cells.map((x) => x.old)); return foundIn(now, mineIds(cmp, pair.old.filter((s) => !used.has(s)).map((s) => s.cell))) })
    return { steps: [...insteadOf(now, [next]), ...lostLinks(now, gone, [])], asks: asksFor(cmp, now, gone) }
  } }
}
const replaced = (about: BlockId | string, id: BlockId | undefined, name: 'w:trPr' | 'w:tcPr', changes: readonly PropertyChange[], cmp: Comparison, where: Where): Planned => ({ about, inPlace: true, run: (making, now) => {
  const e = id === undefined ? undefined : now.find(id), step = e === undefined ? undefined : instead(now, withProperties(e, name, (p) => withChanges(p, changes, new Carried(cmp, making, where.came).element)))
  return step === undefined ? notThere : { steps: [step], asks: [] }
} })
function rowArrival(cmp: Comparison, where: Where, table: BlockId, { behind, made, moved }: Arrival): Planned {
  const [anchor] = mineIds(cmp, behind?.blocks ?? []), seat = (now: DocReader): Place | undefined => { if (behind === undefined) return { inside: table, after: null }; const parent = anchor === undefined ? undefined : now.storyOf(anchor)?.pathTo(anchor).at(-2), inside = parent === undefined ? undefined : idOf(parent); return anchor === undefined || inside === undefined ? undefined : { inside, after: anchor } }
  const ids = moved === undefined ? [] : mineIds(cmp, moved.gave.flatMap((u) => u.blocks))
  return { about: ids[0] ?? anchor ?? table, run: (making, now) => {
    const to = seat(now), there = ids.filter((id) => now.find(id) !== undefined), rows = moved === undefined ? new Carried(cmp, making, where.came).blocks(made.flatMap((u) => u.blocks)) : []
    return to === undefined || there.length + rows.length === 0 ? notThere : { steps: [moved === undefined ? putting(to, rows) : { kind: 'move', ids: there, ...to }], asks: [] }
  } }
}
function rowsGone(cmp: Comparison, table: BlockId, units: readonly Unit[]): Planned {
  const ids = new Set(mineIds(cmp, units.flatMap((u) => u.blocks)))
  return { about: [...ids][0] ?? table, run: (_making, now) => {
    const t = now.find(table), rows = t === undefined ? [] : rowsOf(t), numbers = new Set(rows.flatMap((r, i) => (ids.has(idOf(r) ?? table) ? [i] : []))), gone = rows.filter((_, i) => numbers.has(i))
    if (t === undefined || numbers.size < units.length) return notThere
    return { steps: [...lostLinks(now, gone, []), ...rowsTaken(now, { id: table, element: t, spot: { block: table } }, withoutRows(t, numbers))], asks: asksFor(cmp, now, gone) }
  } }
}
const asRow = (m: Met): readonly [Element, Element] | undefined => { const g = m.gave[0]?.blocks[0], c = m.came[0]?.blocks[0]; return g === undefined || c === undefined ? undefined : [g, c] }
export type PlansInside = (cmp: Comparison, where: Where, g: Element, c: Element, inside: BlockId) => readonly Plan[]
export function tablePlans(cmp: Comparison, where: Where, g: Element, c: Element, plansInside: PlansInside): readonly Plan[] {
  const [id] = mineIds(cmp, [g]), gaveRows = rowsOf(g), cameRows = rowsOf(c), old = gaveRows.map(seatsOf), now = cameRows.map(seatsOf), matching = matched(rowUnits(cmp.gave, where.gave, gaveRows, old), rowUnits(cmp.came, where.came, cameRows, now)), { met, gone, arrivals } = matching, changed = new Set<Element>()
  if (id === undefined) { cmp.say(notThere); return [] }
  const numberOf = new Map([...gaveRows.entries(), ...cameRows.entries()].map(([i, e]) => [e, i])), pairs = met.flatMap((m): readonly RowPair[] => { const row = asRow(m); return row === undefined ? [] : [{ gave: row[0], came: row[1], old: old[numberOf.get(row[0]) ?? -1] ?? [], now: now[numberOf.get(row[1]) ?? -1] ?? [] }] })
  const wide = widthOf(old, g), wideNow = widthOf(now, c), shape = shapeOf(cmp, where, pairs, wide, wideNow), settings = changesOf(g, c, 'w:tblPr', (name) => (name === 'w:tblStyle' ? sameStyle(cmp, 'table', valueOf(child(g, 'w:tblPr'), name), valueOf(child(c, 'w:tblPr'), name)) : undefined), (name) => (name === 'w:tblCellMar' ? alike(tableMargin(cmp.gave, g), tableMargin(cmp.came, c)) : name === 'w:tblBorders' ? alike(tableLines(cmp.gave, g), tableLines(cmp.came, c)) : undefined)), widths = resized(widthsOf(g), widthsOf(c))
  const sizes = [{ rows: gaveRows.length, columns: wide }, { rows: cameRows.length, columns: wideNow }] as const, rowPlans: Plan[] = [], cellPlans: Plan[] = [], contents: Plan[] = []
  for (const m of met) { const row = asRow(m), [own] = row === undefined ? [] : mineIds(cmp, [row[0]]); if (!m.sure && own !== undefined && cmp.pointed.has(own)) cmp.ask({ place: cmp.mine.placeOf(own), why: 'Something in this row is linked or has a comment, and Office changed the row so much that we matched it by its position. Check that it is still the right one' }) }
  for (const [pair, cells] of shape.cells) {
    const trChanges = [...trackedMarks(child(pair.gave, 'w:trPr'), child(pair.came, 'w:trPr')), ...changesOf(pair.gave, pair.came, 'w:trPr')], [row] = mineIds(cmp, [pair.gave]), already = rowPlans.length + cellPlans.length + contents.length
    if (trChanges.length > 0) rowPlans.push(replaced(row ?? id, row, 'w:trPr', trChanges, cmp, where))
    for (const { old: from, now: to } of cells) {
      const [cell] = mineIds(cmp, [from.cell]), before = cellDress(cmp.gave, g, from, sizes[0]), after = cellDress(cmp.came, c, to, sizes[1]), tcChanges = changesOf(from.cell, to.cell, 'w:tcPr', undefined, (name) => { const field = dressed.get(name); return field === undefined ? undefined : alike(before[field], after[field]) })
      if (tcChanges.length > 0) cellPlans.push(replaced(cell ?? id, cell, 'w:tcPr', tcChanges, cmp, where))
      if (cell !== undefined) contents.push(...plansInside(cmp, { ...where, gaveInside: before.inside, cameInside: after.inside }, from.cell, to.cell, cell))
    }
    if (rowPlans.length + cellPlans.length + contents.length > already) changed.add(pair.gave)
  }
  tellTwins(cmp, matching, changed)
  const structural = shape.moved || !shape.plain, outer = structural || settings.length > 0 || widths ? [tableShape(cmp, where, g, c, shape, settings, structural || widths)] : []
  const each: readonly Plan[] = [...rowPlans, ...cellPlans, ...contents], inside = each.length > mostApart ? [{ parts: each.flatMap((p) => ('parts' in p ? p.parts : [p])) }] : each, rows = [...arrivals.map((a) => rowArrival(cmp, where, id, a)).reverse(), ...gone.map((units) => rowsGone(cmp, id, units))]
  return shape.plain ? [...outer, ...rows, ...inside] : [{ parts: [...outer, ...inside].flatMap((p) => ('parts' in p ? p.parts : [p])) }, ...rows]
}
