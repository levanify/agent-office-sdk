import { Schema } from 'effect'
import { defineEdit, isRefusal } from '@office/core'
import { Remove, Removed, identify, type ArrangementState } from '../../model/page-arrangement.ts'
import { pageEdit } from '../undo/restore-pages.ts'
export const deletePages = defineEdit<ArrangementState, ArrangementState>()({
  ...pageEdit,
  name: 'deletePages',
  role: 'editor',
  says: 'Remove selected PDF pages after checking destinations and fields. Reject orphan references or redirect them to a surviving page',
  input: Remove,
  stored: Removed,
  example: { ids: ['4 0 R'], destinationPolicy: 'reject' },
  resolve: (state, input, context) => {
    const pages = identify(state, context)
    if (isRefusal(pages)) return pages
    return Schema.decodeUnknownSync(Removed)({
      prior: pages.map(({ id, angle }) => ({ id, angle })),
      ids: input.ids,
      redirect: input.destinationPolicy === 'reject' ? null : input.destinationPolicy.redirect,
    })
  },
})
