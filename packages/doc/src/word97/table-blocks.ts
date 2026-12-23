import { element, withChildren, type Element } from '@office/ooxml'
import { put, setting } from '../model/tree.ts'
import type { Settings } from './changes.ts'
import { rowOf, type OldCell, type OldRow } from './row-look.ts'

interface MadeRow {
  readonly cells: readonly (readonly Element[])[]
  readonly shape: OldRow | undefined
}
const deepest = 10,
  nearlySame = 15,
  usualCell = 1440
class OpenTable {
  readonly #rows: MadeRow[] = []
  #cells: readonly (readonly Element[])[] = []
  #blocks: readonly Element[] = []
  add(block: Element): void {
    this.#blocks = [...this.#blocks, block]
  }
  endCell(always = false): void {
    if (!always && this.#blocks.length === 0) return
    this.#cells = [...this.#cells, this.#blocks]
    this.#blocks = []
  }
  endRow(shape: OldRow | undefined): void {
    this.endCell()
    this.#rows.push({ cells: this.#cells, shape })
    this.#cells = []
  }
  end(): Element | undefined {
    this.endCell()
    if (this.#cells.length > 0) this.endRow(undefined)
    return tableOf(this.#rows)
  }
}
export interface NextParagraph {
  readonly depth: number
  readonly cellEnd: boolean
  readonly rowEnd: Settings | undefined
  readonly made: Element | undefined
}
export class TableBlocks {
  readonly #out: Element[] = []
  readonly #open: OpenTable[] = []
  add({ depth, cellEnd, rowEnd, made }: NextParagraph): void {
    const wanted = Math.min(depth, deepest)
    while (this.#open.length > wanted) this.#close()
    while (this.#open.length < wanted) this.#open.push(new OpenTable())
    const table = this.#open.at(-1)
    if (table === undefined) {
      if (made !== undefined) this.#out.push(made)
      return
    }
    if (rowEnd !== undefined) {
      table.endRow(rowOf(rowEnd))
      return
    }
    if (made !== undefined) table.add(made)
    if (cellEnd) table.endCell(true)
  }
  end(): readonly Element[] {
    while (this.#open.length > 0) this.#close()
    return this.#out
  }
  #close(): void {
    const made = this.#open.pop()?.end(),
      outer = this.#open.at(-1)
    if (made === undefined) return
    if (outer === undefined) this.#out.push(made)
    else outer.add(made)
  }
}
interface Seat {
  readonly from: number
  readonly to: number
  readonly look: Element
  readonly blocks: readonly Element[]
}
function seatsOf({ cells, shape }: MadeRow): readonly Seat[] {
  const looks: OldCell[] = [...(shape?.cells ?? [])]
  while (looks.length < cells.length) {
    const from = looks.at(-1)?.to ?? 0
    looks.push({
      from,
      to: from + usualCell,
      joins: undefined,
      look: element('w:tcPr', {}, [element('w:tcW', { 'w:w': usualCell, 'w:type': 'dxa' })]),
    })
  }
  const out: Seat[] = []
  looks.forEach(({ from, to, joins, look }, i) => {
    const blocks = cells[i] ?? [],
      before = out.at(-1)
    if (joins === 'left' && before !== undefined)
      out[out.length - 1] = { ...before, to, blocks: hasWords(blocks) ? [...before.blocks, ...blocks] : before.blocks }
    else out.push({ from, to, look, blocks })
  })
  return out
}
const hasWords = (blocks: readonly Element[]): boolean =>
  blocks.some((b) => b.children.some((c) => typeof c !== 'string' && c.name !== 'w:pPr'))
function tableOf(rows: readonly MadeRow[]): Element | undefined {
  const all = rows.map((row) => ({ row, seats: seatsOf(row) })).filter(({ seats }) => seats.length > 0),
    first = all[0]
  if (first === undefined) return undefined
  const edges: number[] = []
  for (const edge of all.flatMap(({ seats }) => seats.flatMap((s) => [s.from, s.to])).toSorted((a, b) => a - b))
    if (edges.length === 0 || edge - (edges.at(-1) ?? 0) > nearlySame) edges.push(edge)
  const columnAt = (edge: number): number => {
    let low = 0,
      high = edges.length - 1
    while (low < high) {
      const middle = (low + high + 1) >> 1
      if ((edges[middle] ?? 0) <= edge) low = middle
      else high = middle - 1
    }
    return low
  }
  const { shape } = first.row,
    left = edges[0] ?? 0
  let look = element('w:tblPr', {}, [
    element('w:tblW', { 'w:w': Math.max(0, (edges.at(-1) ?? 0) - left), 'w:type': 'dxa' }),
  ])
  if (shape?.rightToLeft === true) look = put(look, element('w:bidiVisual'))
  if (shape?.align !== undefined && shape.align !== 'left') look = put(look, setting('w:jc', shape.align))
  else if (left + (shape?.gap ?? 0) !== 0)
    look = put(look, element('w:tblInd', { 'w:w': left + (shape?.gap ?? 0), 'w:type': 'dxa' }))
  if ((shape?.borders.length ?? 0) > 0) look = put(look, element('w:tblBorders', {}, shape?.borders ?? []))
  look = put(look, element('w:tblLayout', { 'w:type': 'fixed' }))
  const side = (name: string): Element => element(name, { 'w:w': shape?.gap ?? 0, 'w:type': 'dxa' })
  look = put(look, element('w:tblCellMar', {}, [side('w:left'), side('w:right')]))
  const shared = JSON.stringify(shape?.borders ?? [])
  const made = all.map(({ row, seats }): Element => {
    let at = columnAt(seats[0]?.from ?? 0),
      rowLook = row.shape?.look ?? element('w:trPr')
    if (at > 0)
      rowLook = put(
        put(rowLook, setting('w:gridBefore', at)),
        element('w:wBefore', { 'w:w': (edges[at] ?? 0) - left, 'w:type': 'dxa' }),
      )
    const cells = seats.map(({ to, look: own, blocks }): Element => {
      const next = Math.max(at + 1, columnAt(to)),
        spans = next - at
      at = next
      const last = blocks.at(-1),
        words = last === undefined || last.name !== 'w:p' ? [...blocks, element('w:p')] : blocks
      return element('w:tc', {}, [spans === 1 ? own : put(own, setting('w:gridSpan', spans)), ...words])
    })
    const borders = row.shape?.borders ?? [],
      other = borders.length > 0 && JSON.stringify(borders) !== shared
    return withChildren(element('w:tr'), [
      ...(other ? [element('w:tblPrEx', {}, [element('w:tblBorders', {}, borders)])] : []),
      ...(rowLook.children.length === 0 ? [] : [rowLook]),
      ...cells,
    ])
  })
  return element('w:tbl', {}, [
    look,
    element(
      'w:tblGrid',
      {},
      edges.slice(1).map((edge, i) => element('w:gridCol', { 'w:w': edge - (edges[i] ?? 0) })),
    ),
    ...made,
  ])
}
