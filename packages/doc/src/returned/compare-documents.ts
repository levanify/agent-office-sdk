import { pairLines } from '@office/core'
import { elementsOf, type Element } from '@office/ooxml'
import { describe } from '../model/address.ts'
import type { DocReader } from '../model/doc.ts'
import { paragraphsIn, rowsOf, type Section } from '../model/flow.ts'
import { noLayers } from '../model/formatting.ts'
import { pageShape } from '../model/measures.ts'
import { readBlockId } from '../model/ids.ts'
import type { StyleLayers } from '../model/style-sheet.ts'
import { columnLetters, seatsOf, type Seat } from '../model/table-grid.ts'
import { idOf } from '../model/tree.ts'
import { textInside, textOfBlock } from '../read/block-words.ts'
import { edgesIn, notesIn, type TextEntry } from '../read/content.ts'
import { hunksOf } from '../read/word-changes.ts'
import { cellDress } from './cell-layers.ts'
import { dressesApart, paragraphsApart, shapesApart, wordsApart, type Dressed } from './compare-looks.ts'

export const comparedCategories = ['words', 'formatting', 'layout'] as const
export type ComparedCategory = (typeof comparedCategories)[number]
export interface DocumentDifference {
  readonly category: ComparedCategory
  readonly change: 'inserted' | 'removed' | 'moved' | 'changed'
  readonly left?: string
  readonly right?: string
  readonly text?: string
  readonly textBefore?: string
  readonly textAfter?: string
  readonly uncertain?: true
}
export interface DocumentComparison {
  readonly differences: readonly DocumentDifference[]
  readonly notCompared: readonly string[]
}
interface Unit {
  readonly doc: DocReader
  readonly place: string
  readonly element: Element
  readonly text: string
  readonly inside: StyleLayers
}
interface Pair {
  readonly left: Unit
  readonly right: Unit
}
interface Table {
  readonly doc: DocReader
  readonly element: Element
  readonly rows: readonly (readonly Seat[])[]
  readonly columns: number
}

const longest = 2_000
const cut = (text: string) => {
  const shown = text.trim() === '' ? 'An empty paragraph' : text
  return shown.length > longest ? `${shown.slice(0, longest)}...` : shown
}
const wordsIn = (text: string) => text.match(/[\p{L}\p{N}]+/gu) ?? []
const lineOf = ({ element, text }: Unit) => ({
  print: text === '' ? '' : `${element.name} ${text}`,
  words: wordsIn(text),
})
const timesIn = (units: readonly Unit[]) => Map.groupBy(units, ({ text }) => text)

class Comparing {
  readonly #differences: DocumentDifference[] = []
  readonly #notCompared = new Set<string>()
  readonly #wanted: ReadonlySet<ComparedCategory>
  constructor(wanted: ReadonlySet<ComparedCategory>) {
    this.#wanted = wanted
  }
  get found(): DocumentComparison {
    return { differences: this.#differences, notCompared: [...this.#notCompared] }
  }
  add(difference: DocumentDifference): void {
    if (this.#wanted.has(difference.category)) this.#differences.push(difference)
  }
  units(left: readonly Unit[], right: readonly Unit[], inside: (pair: Pair) => void): readonly Pair[] {
    const pairing = pairLines(left.map(lineOf), right.map(lineOf)),
      [before, after] = [timesIn(left), timesIn(right)],
      unsure = new Set(pairing.unsure),
      moved = new Set(pairing.moved),
      pairs: Pair[] = []
    const doubt = ({ text }: Unit): { readonly uncertain?: true } => {
      const [a, b] = [before.get(text)?.length ?? 0, after.get(text)?.length ?? 0]
      return text.trim() !== '' && a > 0 && b > 0 && a !== b ? { uncertain: true } : {}
    }
    for (const i of pairing.gone) {
      const unit = left[i]
      if (unit === undefined) continue
      const { place, text } = unit
      this.add({ category: 'words', change: 'removed', left: place, textBefore: cut(text), ...doubt(unit) })
    }
    for (const [j, now] of right.entries()) {
      const was = left[pairing.oldOf[j] ?? -1],
        its = unsure.has(j) ? { uncertain: true as const } : doubt(now),
        { place, text } = now
      if (was === undefined) {
        this.add({ category: 'words', change: 'inserted', right: place, textAfter: cut(text), ...its })
        continue
      }
      const places = { left: was.place, right: place }
      if (moved.has(j)) this.add({ category: 'words', change: 'moved', ...places, textAfter: cut(text), ...its })
      const pair = { left: was, right: now }
      pairs.push(pair)
      inside(pair)
    }
    return pairs
  }
  readonly block = ({ left, right }: Pair): void => {
    if (left.element.name === 'w:tbl' && right.element.name === 'w:tbl') {
      this.#table(tableIn(left), tableIn(right))
      return
    }
    this.#words(left, right)
    const [before, after] = [paragraphsOf(left), paragraphsOf(right)],
      { oldOf } = pairLines(before.map(lineOf), after.map(lineOf))
    for (const [j, now] of after.entries()) {
      const was = before[oldOf[j] ?? -1]
      if (was !== undefined) this.#looks(was, now, { left: left.place, right: right.place })
    }
  }
  #words(left: Unit, right: Unit): void {
    if (left.text === right.text) return
    const places = { left: left.place, right: right.place }
    for (const { before, after } of hunksOf(left.text, right.text))
      this.add({ category: 'words', change: 'changed', ...places, textBefore: cut(before), textAfter: cut(after) })
  }
  #looks(left: Dressed, right: Dressed, places: { readonly left: string; readonly right: string }): void {
    if (!this.#wanted.has('formatting')) return
    const paragraph = paragraphsApart(left, right)
    if (paragraph !== undefined) this.add({ category: 'formatting', change: 'changed', ...places, ...paragraph })
    for (const words of wordsApart(left, right))
      this.add({ category: 'formatting', change: 'changed', ...places, ...words })
    if ([left, right].some(({ doc, element }) => doc.inline(element).pieces.some((x) => x.kind === 'object')))
      this.#notCompared.add(places.right)
  }
  #table(left: Table, right: Table): void {
    const columns = this.#columns(left, right)
    this.units(rowsAsUnits(left), rowsAsUnits(right), (pair) => {
      const before = left.rows[rowsOf(left.element).indexOf(pair.left.element)] ?? [],
        after = right.rows[rowsOf(right.element).indexOf(pair.right.element)] ?? []
      for (const [was, is] of columns) {
        const a = before.find((s) => s.column === was && s.merge !== 'goes-on'),
          b = after.find((s) => s.column === is && s.merge !== 'goes-on')
        if (a !== undefined && b !== undefined) this.#cell(left, a, right, b)
      }
    })
  }
  #cell(left: Table, a: Seat, right: Table, b: Seat): void {
    const [before, after] = [dressOf(left, a), dressOf(right, b)],
      pair = { left: cellUnit(left, a, before.inside), right: cellUnit(right, b, after.inside) },
      values = dressesApart(before, after),
      places = { left: pair.left.place, right: pair.right.place }
    this.block(pair)
    if (values !== undefined) this.add({ category: 'formatting', change: 'changed', ...places, ...values })
  }
  #columns(left: Table, right: Table): readonly (readonly [number, number])[] {
    if (left.columns === right.columns) return Array.from({ length: left.columns }, (_, i) => [i, i])
    const out: (readonly [number, number])[] = []
    this.units(columnsAsUnits(left), columnsAsUnits(right), (pair) => {
      const [a, b] = [left, right].map((t, i) =>
        columnsAsUnits(t).findIndex((u) => u.place === (i === 0 ? pair.left : pair.right).place),
      )
      if (a !== undefined && b !== undefined) out.push([a, b])
    })
    return out
  }
  sections(left: DocReader, right: DocReader, pairs: readonly Pair[]): void {
    const free = new Set(left.sections)
    for (const section of right.sections) {
      const was = sectionFor(left, free, right, section, pairs),
        place = `section ${section.number}`
      if (was === undefined) {
        this.add({ category: 'layout', change: 'inserted', right: place })
        continue
      }
      free.delete(was)
      const values = shapesApart(pageShape(was.properties), pageShape(section.properties))
      if (values !== undefined)
        this.add({ category: 'layout', change: 'changed', left: `section ${was.number}`, right: place, ...values })
    }
    for (const { number } of free) this.add({ category: 'layout', change: 'removed', left: `section ${number}` })
  }
}
function sectionFor(
  left: DocReader,
  free: ReadonlySet<Section>,
  right: DocReader,
  section: Section,
  pairs: readonly Pair[],
): Section | undefined {
  const here = new Set(right.blocks.slice(section.from, section.to).map((b) => b.element)),
    from = new Set(pairs.flatMap((p) => (here.has(p.right.element) ? [p.left.element] : []))),
    shared = (s: Section) => left.blocks.slice(s.from, s.to).filter((b) => from.has(b.element)).length,
    best = [...free].reduce<Section | undefined>(
      (most, s) => (most === undefined || shared(s) > shared(most) ? s : most),
      undefined,
    )
  return best !== undefined && (shared(best) > 0 || left.sections.length === right.sections.length) ? best : undefined
}
function paragraphsOf({ doc, place, element, inside }: Unit): readonly Unit[] {
  const all = element.name === 'w:p' ? [element] : [...paragraphsIn(elementsOf(element))]
  return all.map((p) => ({ doc, place, element: p, text: textOfBlock(doc, p), inside }))
}
function tableIn({ doc, element }: Unit): Table {
  const rows = rowsOf(element).map(seatsOf)
  return { doc, element, rows, columns: Math.max(0, ...rows.flat().map((s) => s.column + s.wide)) }
}
const dressOf = ({ doc, element, rows, columns }: Table, seat: Seat) =>
  cellDress(doc, element, seat, { rows: rows.length, columns })
const placeIn = (doc: DocReader, element: Element) => {
  const id = readBlockId(idOf(element))
  return id === undefined ? 'table cell' : describe(doc, id, element, true)
}
function cellUnit({ doc }: Table, { cell }: Seat, inside: StyleLayers): Unit {
  return { doc, place: placeIn(doc, cell), element: cell, text: textInside(doc, cell), inside }
}
function rowsAsUnits({ doc, element, rows }: Table): readonly Unit[] {
  return rowsOf(element).map((row, i) => {
    const text = (rows[i] ?? []).map((s) => (s.merge === 'goes-on' ? '' : textInside(doc, s.cell))).join(' | ')
    return { doc, place: placeIn(doc, row), element: row, text, inside: noLayers }
  })
}
function columnsAsUnits({ doc, element, rows, columns }: Table): readonly Unit[] {
  return Array.from({ length: columns }, (_, column) => {
    const cells = rows.flatMap((row) => row.filter((s) => s.column === column && s.merge !== 'goes-on')),
      text = cells.map((s) => textInside(doc, s.cell)).join(' | ')
    return { doc, place: `${placeIn(doc, element)} column ${columnLetters(column)}`, element, text, inside: noLayers }
  })
}
const bodyOf = (doc: DocReader): readonly Unit[] =>
  doc.blocks.map(({ kind, number, element }) => ({
    doc,
    place: `${kind} ${number}`,
    element,
    text: textOfBlock(doc, element),
    inside: noLayers,
  }))
const entriesOf = (doc: DocReader, entries: readonly TextEntry[]): readonly Unit[] =>
  entries.flatMap(({ id, place, text }) => {
    const block = readBlockId(id),
      element = block === undefined ? undefined : doc.find(block)
    return element === undefined ? [] : [{ doc, place, element, text, inside: noLayers }]
  })
const edgesOf = (doc: DocReader, kind: string) =>
  entriesOf(
    doc,
    edgesIn(doc).filter((e) => e.kind === kind),
  )

export function compareDocuments(
  left: DocReader,
  right: DocReader,
  categories: readonly ComparedCategory[] = comparedCategories,
): DocumentComparison {
  const comparing = new Comparing(new Set(categories)),
    pairs = comparing.units(bodyOf(left), bodyOf(right), comparing.block)
  comparing.units(entriesOf(left, notesIn(left)), entriesOf(right, notesIn(right)), comparing.block)
  for (const kind of ['header', 'footer']) comparing.units(edgesOf(left, kind), edgesOf(right, kind), comparing.block)
  comparing.sections(left, right, pairs)
  return comparing.found
}
