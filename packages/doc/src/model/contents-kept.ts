import { refuse } from '@office/core'
import { elementsOf, textOf, type Element } from '@office/ooxml'
import { followedContents, type FollowedContents } from './contents-lines.ts'
import type { DocReader } from './doc.ts'
import type { BlockId } from './ids.ts'
import type { Step } from './steps.ts'
import type { Invalid } from './targets.ts'

const looks: ReadonlySet<string> = new Set(['w:pPr', 'w:rPr'])
const said = (e: Element): string => elementsOf(e).map((c) => (looks.has(c.name) ? '' : c.name === 'w:r' ? said(c) : c.name === 'w:t' ? textOf(c) : `<${c.name} ${JSON.stringify(c.attributes)}>${said(c)}${textOf(c)}</>`)).join('')
const takenIn = (step: Step): readonly BlockId[] => (step.kind === 'take' || step.kind === 'move' ? step.ids : [])
const runsFrom = (doc: DocReader, { paragraphs }: FollowedContents): string => {
  const numberOf = (id: BlockId | undefined): number | string => doc.blocks.find((b) => b.id === id)?.number ?? '?'
  return `a table of contents that runs from paragraph ${numberOf(paragraphs[0])} to ${numberOf(paragraphs.at(-1))}`
}
export function whyNotInContents(doc: DocReader, steps: readonly Step[]): Invalid | undefined {
  const all = followedContents(doc), taken = new Set(steps.flatMap(takenIn))
  for (const contents of all) {
    const { paragraphs, lines } = contents, goes = paragraphs.every((id) => taken.has(id))
    for (const step of steps) {
      const before = step.kind === 'instead' && lines.has(step.of) ? doc.find(step.of) : undefined
      if (before !== undefined && step.kind === 'instead' && said(before) !== said(doc.treeOf(step))) return refuse('invalid', `That is a line of ${runsFrom(doc, contents)}. It says what its heading says, so change the heading`)
      if (!goes && takenIn(step).some((id) => lines.has(id))) return refuse('invalid', `That is a part of ${runsFrom(doc, contents)}. Take all of it, or none`)
    }
  }
  return undefined
}
export function whyNoPlaceBehind(doc: DocReader, after: BlockId | null): Invalid | undefined {
  const inside = after === null ? undefined : followedContents(doc).find(({ paragraphs }) => paragraphs.includes(after) && paragraphs.at(-1) !== after)
  return inside === undefined ? undefined : refuse('invalid', `That place is inside ${runsFrom(doc, inside)}. Name a place before or after all of it`)
}
export const linesOfContents = (doc: DocReader): ReadonlySet<BlockId> => new Set(followedContents(doc).flatMap(({ lines }) => [...lines]))
