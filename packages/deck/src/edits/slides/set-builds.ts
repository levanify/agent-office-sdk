import { Schema } from 'effect'
import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { element } from '@office/ooxml'
import { PathInput, resolvePaths } from '../../model/motion-path.ts'
import { buildTree, timelineOn } from '../../model/builds.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { keptXml } from '../../model/parts.ts'
import { numberOfShape } from '../../model/shape-tree.ts'
import { At, changes, shapeAtAddress, slideAt } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

const step = taking({
  at: At,
  phase: Schema.Literals(['entrance', 'emphasis', 'exit']),
  durationMs: Schema.Int.check(Schema.isGreaterThanOrEqualTo(2), Schema.isLessThanOrEqualTo(60_000)),
  delayMs: Schema.optional(Schema.Int.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(60_000))),
})
export const setBuilds = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'setBuilds',
  role: 'editor',
  refuses: ['deleted', 'unsupported'],
  says: 'Set builds or click paths. [] clears that list. Inspect a shape with /at 250 ms.',
  input: taking({
    slide: At,
    builds: Schema.optional(Schema.Array(step).check(Schema.isMaxLength(256))),
    paths: Schema.optional(
      Schema.Array(PathInput).check(Schema.isMaxLength(256)).annotate({
        description: 'Straight segments from the original position. x and y are fractions of slide width and height.',
      }),
    ),
  }),
  resolve: (deck, input) => {
    const slide = slideAt(deck, input.slide)
    if (isRefusal(slide)) return slide
    const tree = deck.tree(slide.path)
    if (tree === undefined) return refuse('deleted', 'That slide has gone')
    const timeline = timelineOn(tree)
    if (timeline === undefined) return refuse('unsupported', 'This slide has imported motion that must be preserved')
    if (input.builds === undefined && input.paths === undefined)
      return refuse('invalid', 'Provide builds, paths or both')
    const paths = input.paths === undefined ? timeline.paths : resolvePaths(deck, slide, input.paths)
    if (isRefusal(paths)) return paths
    const targets = []
    for (const build of input.builds ?? []) {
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
        xml: keptXml(
          element('piece', {}, [
            buildTree(input.builds === undefined ? timeline.steps : targets, paths, timeline.media),
          ]),
        ),
      },
    ])
  },
  example: { slide: 'Slide 1', builds: [{ at: 'Slide 1/Title 1', phase: 'entrance', durationMs: 500 }] },
})
