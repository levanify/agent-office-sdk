import { defineEdit, isRefusal, refuse } from '@office/core'
import { z } from 'zod'
import { checkFields, removing, separated } from '../../model/block-steps.ts'
import type { Doc, DocReader } from '../../model/doc.ts'
import { idsIn } from '../../model/story.ts'
import { Making } from '../../model/making.ts'
import { At, blocksAt, putting, seatAt, Where } from '../../model/targets.ts'
import { child, elementsOf, type Element } from '@office/ooxml'
import { drop, idOf, withProperties } from '../../model/tree.ts'
import { asSteps } from '../undo/put-back.ts'

const withoutSection = (e: Element): Element => (child(child(e, 'w:pPr'), 'w:sectPr') === undefined ? e : withProperties(e, 'w:pPr', (s) => drop(s, 'w:sectPr')))
export const moveBlocks = defineEdit<DocReader, Doc>()({
  ...asSteps, name: 'moveBlocks',
  says: 'Moves paragraphs and tables to another place. They keep the order that they have in the document',
  input: z.strictObject({ blocks: z.array(At).min(1).max(5_000), where: Where }),
  resolve: (doc, input, context) => {
    const found = blocksAt(doc, input.blocks), seat = seatAt(doc, input.where)
    if (isRefusal(found)) return found
    if (isRefusal(seat)) return seat
    const order = new Map([...doc.blocks.map((b) => b.id), ...found.map((b) => b.id)].map((id, i) => [id, i])), blocks = [...found].sort((a, b) => (order.get(a.id) ?? 0) - (order.get(b.id) ?? 0))
    const wrong = checkFields(doc, blocks), moving = new Set<string>(blocks.map((b) => b.id)), making = new Making(doc, context)
    if (wrong !== undefined) return wrong
    if (blocks.some((b) => b.id === seat.inside || idsIn(b.element).includes(seat.inside))) return refuse('invalid', 'A block cannot move into itself')
    if (blocks.some((b) => doc.storyOf(b.id) !== doc.storyOf(seat.inside) && /r:(embed|id|link)"/.test(JSON.stringify(b.element)))) return refuse('invalid', 'A block with a picture or a link cannot move between the text and a header. Add it there again')
    const siblings = elementsOf(doc.find(seat.inside) ?? doc.body.container)
    let { after } = seat
    while (after !== null && moving.has(after)) { const at = siblings.findIndex((e) => idOf(e) === after); after = siblings.slice(0, at).map(idOf).findLast((id) => id !== undefined) ?? null }
    const place = { inside: seat.inside, after }, out = removing(doc, blocks, making.block)
    return making.steps([...out, putting(place, separated(doc, place, blocks.map((b) => withoutSection(b.element)), making.block, moving))])
  },
  example: { blocks: ['paragraph 1'], where: 'end' },
})
