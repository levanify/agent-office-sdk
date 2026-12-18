import type { Clip, Stretch } from '@office/draw/editor'
import { cellWords, type BlockInput, type CellWords } from '../model/content-input.ts'
import type { DocReader } from '../model/doc.ts'
import { blocksInHtml } from './html-blocks.ts'
import type { Flow } from './paragraph-order.ts'
import { deleteBlocks, insertBlocks, setText, splitParagraph } from './raw-edits.ts'
import { replaced, textIn, type Made } from './stretch-edits.ts'

const lengthOf = (block: BlockInput): number => (!('paragraph' in block) ? 0 : typeof block.paragraph === 'string' ? block.paragraph.length : block.paragraph.reduce((sum, run) => sum + ('text' in run ? run.text.length : 1), 0))
const linesOf = (words: CellWords['text']): number => (typeof words === 'object' ? 1 + words.filter((r) => 'text' in r && r.text === '\n').length : 1)
const paragraphsOf = (block: BlockInput): number => ('table' in block ? block.table.content.reduce((sum, row) => sum + row.reduce((all, cell) => all + linesOf(cellWords(cell).text), 0), 0) : 1)
export function pastedBlocks(doc: DocReader, flow: Flow, over: Stretch, blocks: readonly BlockInput[]): Made | undefined {
  const [only, ...more] = blocks, { from, to } = over
  if (only === undefined) return undefined
  if (more.length === 0 && 'paragraph' in only && typeof only.paragraph !== 'string' && only.named === undefined && only.style?.bullet === undefined) {
    const { edits } = from.block === to.block ? { edits: [] } : replaced(doc, flow, over, '')
    return { edits: [...edits, setText(from.block, only.paragraph, { from: from.at, to: from.block === to.block ? to.at : from.at })], after: { block: from.block, by: 0, at: from.at + lengthOf(only) } }
  }
  const { edits, after } = from.block === to.block && from.at === to.at ? { edits: [], after: { block: from.block, by: 0, at: from.at } } : replaced(doc, flow, over, ''), left = from.block === to.block ? textIn(doc, from.block).length - to.at + from.at : after.at + textIn(doc, to.block).length - to.at, count = blocks.reduce((sum, b) => sum + paragraphsOf(b), 0), last = blocks.at(-1) ?? only
  if (after.at === 0) {
    const here = flow.at.get(after.block) ?? 0, above = flow.ids[here - 1], below = flow.ids[here + 1], beside = above === undefined ? below === undefined ? undefined : { block: below, by: -1 } : { block: above, by: count }, goes = left === 0 && 'paragraph' in last && from.block === to.block && beside !== undefined
    return { edits: [...edits, insertBlocks({ before: after.block }, blocks), ...(goes ? [deleteBlocks([after.block])] : [])], after: { ...(goes ? beside : { block: after.block, by: -1 }), at: lengthOf(last) } }
  }
  return { edits: [...edits, ...(after.at < left ? [splitParagraph(after.block, after.at)] : []), insertBlocks({ after: after.block }, blocks)], after: { block: after.block, by: count, at: lengthOf(last) } }
}
export function pasted(doc: DocReader, flow: Flow, over: Stretch, { html }: Clip): Made | undefined { return html === '' ? undefined : pastedBlocks(doc, flow, over, blocksInHtml(html)) }
