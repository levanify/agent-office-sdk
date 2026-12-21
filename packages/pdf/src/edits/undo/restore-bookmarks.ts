import { defineInverse, undoWith, type Inverse } from '@office/core'
import { check, touches, Replacement, type OutlineReader, type OutlineWriter } from '../../model/outline.ts'

export const restoreBookmarks: Inverse<OutlineReader, OutlineWriter, 'restoreBookmarks', Replacement> = defineInverse<OutlineReader, OutlineWriter>()({
  name: 'restoreBookmarks', stored: Replacement, version: 1, refuses: ['changed_since', 'invalid', 'deleted'], check, touches,
  apply: (state, { before, after }) => {
    state.replace(after)
    return undoWith(restoreBookmarks, { before: after, after: before })
  },
})
