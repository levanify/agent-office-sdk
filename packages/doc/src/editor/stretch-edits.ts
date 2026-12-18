import type { RawEdit } from '@office/core'
import { elementsOf, type Element } from '@office/ooxml'
import type { Spot, Stretch } from '@office/draw/editor'
import type { DocReader } from '../model/doc.ts'
import { readBlockId } from '../model/ids.ts'
import { idOf } from '../model/tree.ts'
import type { Flow } from './paragraph-order.ts'
import { deleteBlocks, joinParagraphs, setText, splitParagraph } from './raw-edits.ts'

export interface After { readonly block: string; readonly by: number; readonly at: number }
export interface Made { readonly edits: readonly RawEdit[]; readonly after: After }
export const textIn = (doc: DocReader, block: string): string => { const id = readBlockId(block), p = id === undefined ? undefined : doc.find(id); return p?.name === 'w:p' ? doc.inline(p).text : '' }
const elementsTo = (doc: DocReader, block: string): readonly Element[] => { const id = readBlockId(block); return id === undefined ? [] : doc.storyOf(id)?.pathTo(id) ?? [] }
const pathOf = (doc: DocReader, block: string): readonly string[] => elementsTo(doc, block).map((e) => idOf(e) ?? '')
const standsAlone = (e: Element): boolean => e.name === 'w:p' || e.name === 'w:tbl' || e.name === 'w:sdt'
const emptied = (block: string, from: number, to: number): readonly RawEdit[] => (to > from ? [setText(block, '', { from, to })] : [])
const afterText = (block: string, at: number, text: string): After => { const lines = text.split('\n'), last = lines.at(-1) ?? ''; return lines.length === 1 ? { block, by: 0, at: at + text.length } : { block, by: lines.length - 1, at: last.length } }

export interface Reached { readonly block: string; readonly from: number; readonly to: number; readonly whole: boolean }
export function reached(doc: DocReader, flow: Flow, { from, to }: Stretch): readonly Reached[] {
  return flow.ids.slice(flow.at.get(from.block) ?? 0, (flow.at.get(to.block) ?? -1) + 1).map((block) => {
    const length = textIn(doc, block).length, start = block === from.block ? from.at : 0, end = block === to.block ? to.at : length
    return { block, from: start, to: end, whole: start === 0 && end === length }
  })
}
export function wholeBlocks(doc: DocReader, flow: Flow, { from, to }: Stretch): readonly string[] {
  const first = pathOf(doc, from.block), last = pathOf(doc, to.block), all = reached(doc, flow, { from, to }).flatMap(({ block }) => { const own = elementsTo(doc, block).find((e) => { const id = idOf(e) ?? ''; return !first.includes(id) && !last.includes(id) }); return own !== undefined && standsAlone(own) ? idOf(own) ?? [] : [] })
  return [...new Set(all)]
}
function siblings(doc: DocReader, a: string, b: string): boolean {
  const first = pathOf(doc, a), last = pathOf(doc, b)
  return first.length === last.length && first.slice(0, -1).join() === last.slice(0, -1).join()
}
export function replaced(doc: DocReader, flow: Flow, over: Stretch, text: string): Made {
  const { from, to } = over, length = textIn(doc, from.block).length
  if (from.block === to.block) return { edits: from.at === to.at && text === '' ? [] : [setText(from.block, text, { from: from.at, to: to.at })], after: afterText(from.block, from.at, text) }
  const between = wholeBlocks(doc, flow, over)
  if (!siblings(doc, from.block, to.block)) {
    const held = reached(doc, flow, over).filter((r) => { const path = pathOf(doc, r.block); return !between.some((id) => path.includes(id)) })
    const edits = [...held.flatMap((r) => (r.block === from.block ? (r.to > r.from || text !== '' ? [setText(r.block, text, { from: r.from, to: r.to })] : []) : emptied(r.block, r.from, r.to))), ...(between.length === 0 ? [] : [deleteBlocks(between)])]
    return { edits, after: afterText(from.block, from.at, text) }
  }
  if (from.at === 0 && text === '') return { edits: [...emptied(to.block, 0, to.at), deleteBlocks([from.block, ...between])], after: { block: to.block, by: 0, at: 0 } }
  const rest = [...emptied(to.block, 0, to.at), ...(between.length === 0 ? [] : [deleteBlocks(between)]), joinParagraphs(from.block, to.block)], oneLine = !text.includes('\n')
  const edits = oneLine ? [...(text !== '' || length > from.at ? [setText(from.block, text, { from: from.at, to: length })] : []), ...rest] : [...emptied(from.block, from.at, length), ...rest, setText(from.block, text, { from: from.at, to: from.at })]
  return { edits, after: afterText(from.block, from.at, text) }
}
export function parted(doc: DocReader, flow: Flow, over: Stretch): Made {
  const { edits, after } = over.from.block === over.to.block && over.from.at === over.to.at ? { edits: [], after: { block: over.from.block, by: 0, at: over.from.at } } : replaced(doc, flow, over, '')
  return { edits: [...edits, splitParagraph(after.block, after.at)], after: { block: after.block, by: after.by + 1, at: 0 } }
}
export function spotAfter(doc: DocReader, flow: Flow | undefined, { block, by, at }: After): Spot {
  const start = flow?.at.get(block), id = start === undefined ? undefined : flow?.ids[start + by]
  return id === undefined ? { block, at: Math.min(at, textIn(doc, block).length) } : { block: id, at: Math.min(at, textIn(doc, id).length) }
}
export const childrenBeside = (doc: DocReader, block: string): readonly string[] => {
  const id = readBlockId(block), story = id === undefined ? undefined : doc.storyOf(id), parent = id === undefined ? undefined : story?.pathTo(id).at(-2)
  return (parent === undefined ? story?.blocks ?? [] : elementsOf(parent)).flatMap((e) => (standsAlone(e) ? idOf(e) ?? [] : []))
}
