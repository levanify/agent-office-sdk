import { defineEdit, refuse, undoWith } from '@office/core'
import { Bookmarks, check, Outline, Replacement, touches, type OutlineReader, type OutlineWriter } from '../../model/outline.ts'
import { restoreBookmarks } from '../undo/restore-bookmarks.ts'

export const introduction = Object.freeze([Object.freeze({ title: 'Introduction', page: 1, depth: 0 })])

export const setBookmarks = defineEdit<OutlineReader, OutlineWriter>()({
  name: 'setBookmarks', role: 'editor', version: 1,
  says: 'Replace the PDF outline in reading order with titled destinations at one-based pages and zero-based depths',
  input: Bookmarks, stored: Replacement, refuses: ['invalid', 'deleted', 'changed_since'],
  resolve: (state, entries) => {
    const after = Outline.safeParse(entries.map(({ title, page, depth }) => ({ title, target: state.targets[page - 1], depth })))
    return after.success ? { before: state.outline, after: after.data } : refuse('invalid', 'Choose a bookmark destination within this file')
  },
  check, touches,
  apply: (state, { before, after }) => {
    state.replace(after)
    return undoWith(restoreBookmarks, { before: after, after: before })
  },
  example: introduction,
})
