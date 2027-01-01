import { Schema } from 'effect'
import { taking, isRefusal, refuse, type Refusal } from '@office/core'
import { elementsOf, mapElements, withAttributes } from '@office/ooxml'
import type { DeckChange } from './changes.ts'
import type { DeckReader } from './deck.ts'
import { compatiblePair } from './morph.ts'
import { readPiece } from './pieces.ts'
import { ShapeName } from './place-input.ts'
import { pieceChange } from './shape-changes.ts'
import { aboutShape } from './shape-tree.ts'
import { shapesOn } from './shapes.ts'
import type { SlideEntry } from './slides.ts'
import { At, shapeAtAddress } from './targets.ts'

export const MorphMatch = taking({
  from: At.annotate({ description: 'Object on the preceding slide' }),
  to: At.annotate({ description: 'Object on this slide' }),
  renameBoth: ShapeName.check(Schema.isMinLength(3), Schema.isPattern(/^!!\S/)).annotate({
    description: 'Rename both objects to this unique !! name',
  }),
})
export type MorphMatch = typeof MorphMatch.Type
export function pairShapes(
  deck: DeckReader,
  slide: SlideEntry,
  matches: readonly MorphMatch[],
): readonly DeckChange[] | Refusal<'invalid'> {
  const previous = deck.slides[deck.slides.findIndex((s) => s.id === slide.id) - 1]
  if (previous === undefined) return refuse('invalid', 'Choose a slide with a preceding slide')
  const changes: DeckChange[] = [],
    used = new Set<string>(),
    names = new Set<string>()
  const all = [...shapesOn(deck.tree(previous.path)), ...shapesOn(deck.tree(slide.path))]
  for (const { from, to, renameBoth } of matches) {
    const source = shapeAtAddress(deck, from),
      target = shapeAtAddress(deck, to)
    if (isRefusal(source)) return source
    if (isRefusal(target)) return target
    if (source.slide.id !== previous.id || target.slide.id !== slide.id || !compatiblePair(source.shape, target.shape))
      return refuse('invalid', 'Pair compatible visible objects on consecutive slides')
    const label = renameBoth.toLowerCase()
    if (
      names.has(label) ||
      all.some((s) => s.name.toLowerCase() === label && s.id !== source.shape.id && s.id !== target.shape.id)
    )
      return refuse('invalid', 'Use a unique !! name for each pair')
    names.add(label)
    for (const { slide: owner, shape, found } of [source, target]) {
      if (used.has(shape.id) || found.cell !== undefined || found.mark !== undefined)
        return refuse('invalid', 'Use a whole object only once')
      used.add(shape.id)
      const about = aboutShape(shape.element)
      if (about === undefined) return refuse('invalid', 'Choose an object with a native name')
      const piece = mapElements(readPiece(shape.element, 'about'), (e) =>
        e === about ? withAttributes(e, { name: renameBoth }) : e,
      )
      changes.push(pieceChange(owner.id, shape.id, 'about', ...elementsOf(piece)))
    }
  }
  return changes
}
