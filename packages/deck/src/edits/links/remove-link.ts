import { Schema } from 'effect'
import { defineEdit, isRefusal, UserText } from '@office/core'
import { endedLinks, EndInput, endReasons, typedFromOld } from '@office/draw'
import type { DeckChange } from '../../model/changes.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { freeField } from '../../model/link-fields.ts'
import { changedFields } from '../../model/linked-text.ts'
import { changes } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'
const readUserText = Schema.decodeUnknownSync(UserText)

export const removeLink = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'removeLink',
  role: 'editor',
  refuses: ['deleted', ...endReasons],
  says: 'Unlink, keeping the value.',
  input: EndInput,
  resolve: (deck, input, context) => {
    const ended = endedLinks(deck, input, context)
    if (isRefusal(ended)) return ended
    const notes = ended.unconfirmed.flatMap(({ at }): readonly DeckChange[] => {
      const source = typedFromOld(context, readUserText(at.replace(/\/t_[^/]*$/, '')))
      return source === undefined ? [] : [{ kind: 'source', id: source.id, source }]
    })
    return changes(deck, [
      ...changedFields(deck, ended.links, freeField).changes,
      ...ended.links.map(({ id }) => ({ kind: 'link', id }) as const),
      ...notes,
    ])
  },
  example: { at: 'Slide 1/Title 1' },
})
