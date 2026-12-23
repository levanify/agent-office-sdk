import { defineEdit, refuse, undoWith, type Edit } from '@office/core'
import { check, destinations, Replacement, SetBookmarks, touches, type OutlineState } from '../../model/outline.ts'
import { introduction, setBookmarks as outline } from '../outline/set-bookmarks.ts'

export const firstOutline = Object.freeze({ revision: 0, entries: introduction })
export const setBookmarks: Edit<OutlineState, OutlineState, 'setBookmarks', SetBookmarks, Replacement> = defineEdit<
  OutlineState,
  OutlineState
>()({
  name: 'setBookmarks',
  role: outline.role,
  version: outline.version,
  says: outline.says,
  input: SetBookmarks,
  stored: Replacement,
  refuses: ['invalid', 'deleted', 'changed_since'],
  resolve: ({ bookmarks }, { revision, entries }, context) => {
    if (bookmarks === undefined) {
      context.leaveToServer?.()
      return refuse('invalid', 'Use the original PDF to replace bookmarks')
    }
    if (revision !== context.baseRevision) return refuse('changed_since', 'Use the revision of the PDF you read')
    const after = destinations(bookmarks.targets, entries)
    return after === undefined
      ? refuse('invalid', 'Choose a bookmark destination within this file')
      : { before: bookmarks.outline, after }
  },
  check: ({ bookmarks }, change) => {
    if (bookmarks === undefined) return refuse('invalid', 'This PDF outline cannot be changed')
    return (
      check(bookmarks, change) ??
      (bookmarks.supports(change) ? undefined : refuse('invalid', 'This PDF cannot save the new outline'))
    )
  },
  touches,
  apply: ({ bookmarks }, change) => {
    bookmarks?.apply(change)
    return undoWith(setBookmarks, { before: change.after, after: change.before })
  },
  example: firstOutline,
})
