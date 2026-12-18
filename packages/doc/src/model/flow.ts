import { child, childrenOf, element, elementsOf, type Element } from '@office/ooxml'
import type { BlockId } from './ids.ts'
import { idOf } from './tree.ts'

export interface Block {
  readonly id: BlockId
  readonly kind: 'paragraph' | 'table'
  readonly element: Element
  readonly number: number
}
export interface Section {
  readonly id: BlockId
  readonly number: number
  readonly properties: Element
  readonly from: number
  readonly to: number
}
const wraps: ReadonlySet<string> = new Set(['w:sdt', 'w:sdtContent', 'w:customXml', 'w:ins', 'w:moveTo'])

export function* flowing(children: readonly Element[]): Generator<Element> {
  for (const c of children) {
    if (c.name === 'w:p' || c.name === 'w:tbl') yield c
    else if (wraps.has(c.name)) yield* flowing(elementsOf(c))
  }
}
export function blocksOf(children: readonly Element[], before: readonly Block[] = []): readonly Block[] {
  const out: Block[] = [], all = [...flowing(children)], fewer = before.length - all.length
  let paragraphs = 0, tables = 0, shift = 0
  for (const [i, e] of all.entries()) {
    const was = before[i + shift]?.element === e ? before[i + shift] : before[i + fewer]?.element === e ? before[i + (shift = fewer)] : undefined, id = was?.id ?? idOf(e)
    if (id === undefined) continue
    const kind = e.name === 'w:p' ? 'paragraph' : 'table', number = kind === 'paragraph' ? ++paragraphs : ++tables
    out.push(was?.number === number ? was : { id, kind, element: e, number })
  }
  return out
}
export function sectionsOf(container: Element, blocks: readonly Block[]): readonly Section[] {
  const out: Section[] = []
  let from = 0
  for (const [i, b] of blocks.entries()) {
    const properties = b.kind === 'paragraph' ? child(child(b.element, 'w:pPr'), 'w:sectPr') : undefined
    if (properties === undefined) continue
    out.push({ id: b.id, number: out.length + 1, properties, from, to: i + 1 })
    from = i + 1
  }
  const last = elementsOf(container).findLast((c) => c.name === 'w:sectPr'), id = idOf(last ?? container)
  if (id !== undefined) out.push({ id, number: out.length + 1, properties: last ?? element('w:sectPr'), from, to: blocks.length })
  return out
}
export function* paragraphsIn(children: readonly Element[]): Generator<Element> {
  for (const e of flowing(children)) {
    if (e.name === 'w:p') { yield e; continue }
    for (const row of rowsOf(e)) for (const cell of cellsOf(row)) yield* paragraphsIn(elementsOf(cell))
  }
}
const inner = (parent: Element, name: string): readonly Element[] => elementsOf(parent).flatMap((c) => (c.name === name ? [c] : c.name === 'w:sdt' || c.name === 'w:customXml' ? inner(child(c, 'w:sdtContent') ?? c, name) : []))
export const rowsOf = (table: Element): readonly Element[] => inner(table, 'w:tr')
export const cellsOf = (row: Element): readonly Element[] => inner(row, 'w:tc')
export const gridOf = (table: Element): readonly Element[] => childrenOf(child(table, 'w:tblGrid'), 'w:gridCol')
