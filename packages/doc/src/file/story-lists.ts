import type { ListLabel } from '../model/numbering.ts'
import type { StoryBlock, StoryParagraph, StoryTable } from './story-parts.ts'

export interface ListedParagraph extends StoryParagraph {
  readonly label: ListLabel
}
export interface ListNode {
  readonly own: ListedParagraph | undefined
  readonly deeper: readonly ListNode[]
}
export interface StoryList {
  readonly kind: 'list'
  readonly list: string
  readonly items: readonly ListNode[]
}
function nested(items: readonly ListedParagraph[], depth: number): readonly ListNode[] {
  const own = items.flatMap(({ label }, i) => (label.depth <= depth ? [i] : [])),
    starts = own[0] === 0 || items.length === 0 ? own : [-1, ...own]
  return starts.map((start, i) => ({
    own: start < 0 ? undefined : items[start],
    deeper: nested(items.slice(start + 1, starts[i + 1]), depth + 1),
  }))
}
export function groupedLists(blocks: readonly StoryBlock[]): readonly (StoryParagraph | StoryTable | StoryList)[] {
  const out: (StoryParagraph | StoryTable | StoryList)[] = []
  let items: ListedParagraph[] = []
  const close = (): void => {
    const list = items[0]?.label.list
    if (list !== undefined) out.push({ kind: 'list', list, items: nested(items, 0) })
    items = []
  }
  for (const block of blocks) {
    if (block.kind === 'table' || block.label === undefined) {
      close()
      out.push(block)
      continue
    }
    const { label } = block
    if (items[0] !== undefined && items[0].label.list !== label.list) close()
    items.push({ ...block, label })
  }
  close()
  return out
}
export class ListCounts {
  readonly #counts = new Map<string, readonly (number | undefined)[]>()
  restart({ list, depth, level, number }: ListLabel): number | undefined {
    const counts = this.#counts.get(list) ?? [],
      expected = (counts[depth] ?? level.start - 1) + 1
    this.#counts.set(list, [...Array.from({ length: depth }, (_, i) => counts[i]), number])
    return level.format === 'bullet' || level.format === 'none' || expected === number ? undefined : number
  }
}
