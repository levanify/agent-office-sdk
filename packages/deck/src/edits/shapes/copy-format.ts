import { Schema } from 'effect'
import { taking, defineEdit, isRefusal, placeFrom, record, refuse, UserText } from '@office/core'
import { anchorOf } from '../../model/address.ts'
import { DeckChanges, type DeckChange } from '../../model/changes.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import {
  copiedLook,
  copiedWords,
  formatGroups,
  formatTarget,
  groupsFor,
  sourceFormat,
  transferable,
} from '../../model/format-transfer.ts'
import { pieceChange } from '../../model/shape-changes.ts'
import { At, bodyChange, changes, textAt } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

export const copyFormat = defineEdit<DeckReader, Deck>()({
  name: 'copyFormat',
  version: 1,
  role: 'editor',
  refuses: ['invalid', 'deleted', 'not_allowed', 'unsupported'],
  says: 'Copy selected formatting. Keep text, links and geometry. Fetch Format of Slide 1/Title 1 for attributes or Text format of Slide 1/Title 1 for runs.',
  input: taking({
    source: At,
    targets: Schema.Array(At).check(Schema.isMinLength(1), Schema.isMaxLength(1000)),
    attributes: Schema.Array(Schema.Literals(formatGroups))
      .check(Schema.isMinLength(1), Schema.isMaxLength(5))
      .annotate({ description: 'Copy selected formats only. Use the first source text run or paragraph.' }),
  }),
  stored: record({ sample: UserText, visual: Schema.Boolean, words: Schema.Boolean, next: DeckChanges }),
  resolve: (deck, { source, targets, attributes }) => {
    const from = formatTarget(deck, source)
    if (isRefusal(from)) return from
    const wanted = new Set(attributes)
    if (wanted.size !== attributes.length) return refuse('invalid', 'Choose each format once')
    const formats = sourceFormat(deck, from)
    if (isRefusal(formats)) return formats
    for (const key of wanted) {
      if (!groupsFor(from).includes(key)) return refuse('invalid', 'This source does not support ' + key)
      if (!transferable(formats[key]))
        return refuse('unsupported', 'The selected format relies on a group or related file')
    }
    const sample = anchorOf(from.found)
    const seen = new Set([sample])
    const visual = wanted.has('fill') || wanted.has('line') || wanted.has('effects')
    const words = wanted.has('text') || wanted.has('paragraph')
    const steps: DeckChange[] = []
    for (const address of targets) {
      const target = formatTarget(deck, address)
      if (isRefusal(target)) return target
      const id = anchorOf(target.found)
      if (seen.has(id)) return refuse('invalid', 'Use distinct targets and leave out the source')
      seen.add(id)
      if (attributes.some((key) => !groupsFor(target).includes(key)))
        return refuse('invalid', address + ' cannot receive all the selected formats')
      if (visual)
        steps.push(pieceChange(target.slide.id, target.shape.id, 'look', ...copiedLook(target, formats, wanted)))
      if (words) {
        const place = textAt(deck, address)
        if (isRefusal(place)) return place
        steps.push(bodyChange(place, copiedWords(place.body, formats, wanted)))
      }
    }
    return { sample, visual, words, next: changes(deck, steps) }
  },
  check: (deck, step) => asChanges.check(deck, step.next),
  touches: (deck, step) => [
    ...asChanges.touches(deck, step.next),
    ...(step.visual ? [{ uses: placeFrom(step.sample + '/look'), what: 'format' as const }] : []),
    ...(step.words ? [{ uses: placeFrom(step.sample), what: 'content' as const }] : []),
  ],
  apply: (deck, step) => asChanges.apply(deck, step.next),
  example: { source: 'Slide 3/Oval 2', targets: ['Slide 3/Rectangle 3'], attributes: ['fill', 'line'] },
})
