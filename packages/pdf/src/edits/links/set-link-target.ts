import { defineEdit, placeOf, refuse, undoWith, type Edit } from '@office/core'
import { Destination, LinkId, Retarget, type LinkReader, type LinkWriter } from '../../model/links.ts'
import type { z } from 'zod'

export const firstPage = Object.freeze({ id: LinkId.parse('l_8g0R'), target: 1 })

export const setLinkTarget: Edit<LinkReader, LinkWriter, 'setLinkTarget', z.infer<typeof Destination>, Retarget> = defineEdit<LinkReader, LinkWriter>()({
  name: 'setLinkTarget', role: 'editor', version: 1, input: Destination, stored: Retarget,
  says: 'Change an existing internal PDF link to a one-based destination page',
  refuses: ['invalid', 'deleted', 'changed_since'],
  resolve: (state, { id, target }) => {
    const before = state.links.get(id), after = state.targets[target - 1]
    if (before === undefined) return refuse('deleted', 'That link no longer exists')
    if (after === undefined) return refuse('invalid', 'Choose a destination within this file')
    return { id, before, after }
  },
  check: (state, { id, before, after }) => {
    if (!state.links.has(id) || !state.targets.includes(after)) return refuse('deleted', 'That link or destination no longer exists')
    return state.links.get(id) === before ? undefined : refuse('changed_since', 'The link destination changed')
  },
  touches: (_state, { id, after }) => [{ writes: placeOf(id), what: 'content' }, { uses: placeOf(after), what: 'existence' }],
  apply: (state, { id, before, after }) => {
    state.repoint(id, after)
    return undoWith(setLinkTarget, { id, before: after, after: before })
  },
  example: firstPage,
})
