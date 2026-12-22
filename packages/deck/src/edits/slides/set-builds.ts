import { z } from 'zod'
import { defineEdit, isRefusal, refuse } from '@office/core'
import { element } from '@office/ooxml'
import { buildTree, buildsOn } from '../../model/builds.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { keptXml } from '../../model/parts.ts'
import { numberOfShape } from '../../model/shape-tree.ts'
import { At, changes, shapeAtAddress, slideAt } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

const step = z.strictObject({
  at: At,
  phase: z.enum(['entrance', 'emphasis', 'exit']),
  durationMs: z.int().min(2).max(60_000),
  delayMs: z.int().min(0).max(60_000).optional(),
})
export const setBuilds = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'setBuilds',
  role: 'editor',
  refuses: ['deleted', 'unsupported'],
  says: 'Set ordered slide builds. Fade in, pulse or fade out. [] clears. Inspect a shape at a time with /at 250 ms',
  input: z.strictObject({ slide: At, builds: z.array(step).max(256) }),
  resolve: (deck, input) => {
    const slide = slideAt(deck, input.slide)
    if (isRefusal(slide)) return slide
    const tree = deck.tree(slide.path)
    if (tree === undefined) return refuse('deleted', 'That slide has gone')
    if (buildsOn(tree) === undefined)
      return refuse('unsupported', 'This slide has imported motion that must be preserved')
    const targets = []
    for (const build of input.builds) {
      const place = shapeAtAddress(deck, build.at)
      if (isRefusal(place)) return place
      if (place.slide.id !== slide.id || place.found.cell !== undefined || place.found.mark !== undefined)
        return refuse('invalid', 'Choose a whole shape on this slide')
      if (build.phase === 'emphasis' && build.durationMs % 2 !== 0)
        return refuse('invalid', 'Use an even duration for the two halves of a pulse')
      const number = numberOfShape(place.shape.element)
      if (!/^[1-9]\d*$/.test(number)) return refuse('unsupported', 'The object has no native drawing number')
      targets.push({ number, phase: build.phase, durationMs: build.durationMs, delayMs: build.delayMs ?? 0 })
    }
    return changes(deck, [
      {
        kind: 'slidePiece',
        piece: 'timing',
        slide: slide.id,
        xml: keptXml(element('piece', {}, [buildTree(targets)])),
      },
    ])
  },
  example: { slide: 'Slide 1', builds: [{ at: 'Slide 1/Title 1', phase: 'entrance', durationMs: 500 }] },
})
