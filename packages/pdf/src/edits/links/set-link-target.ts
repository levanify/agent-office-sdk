import { defineEdit, undoWith, type Edit } from '@office/core'
import {
  Destination,
  check,
  resolve,
  touches,
  LinkId,
  Retarget,
  type LinkReader,
  type LinkWriter,
} from '../../model/links.ts'
import { Schema } from 'effect'

export const firstPage = Object.freeze({ id: Schema.decodeUnknownSync(LinkId)('l_8g0R'), target: 1 })

export const setLinkTarget: Edit<LinkReader, LinkWriter, 'setLinkTarget', typeof Destination.Type, Retarget> =
  defineEdit<LinkReader, LinkWriter>()({
    name: 'setLinkTarget',
    role: 'editor',
    version: 1,
    input: Destination,
    stored: Retarget,
    says: 'Change an existing internal PDF link to a one-based destination page',
    refuses: ['invalid', 'deleted', 'changed_since'],
    resolve,
    check,
    touches,
    apply: (state, { id, before, after }) => {
      state.repoint(id, after)
      return undoWith(setLinkTarget, { id, before: after, after: before })
    },
    example: firstPage,
  })
