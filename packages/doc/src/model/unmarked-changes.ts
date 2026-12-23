import type { RawEdit } from '@office/core'
import type { DocReader } from './doc.ts'
import { switchOf } from './tree.ts'

const notice = 'Track Changes is on in this file, but changes made here are saved without marks'
const neverMarked: ReadonlySet<string> = new Set([
  'reviewChanges',
  'rename',
  'addComment',
  'replyToComment',
  'editComment',
  'resolveComment',
  'deleteComment',
  'citeSource',
  'removeSource',
])

export const tracksChanges = (doc: DocReader): boolean =>
  switchOf(doc.tree(doc.related('settings') ?? ''), 'w:trackRevisions') === true
export const unmarkedNotes = (doc: DocReader): readonly string[] => (tracksChanges(doc) ? [notice] : [])
export const onceEdited = (doc: DocReader): { readonly onceEdited?: readonly string[] } =>
  tracksChanges(doc) ? { onceEdited: [notice] } : {}
export const leftUnmarked = (doc: DocReader, edits: readonly RawEdit[]): readonly string[] =>
  edits.some(({ edit, tracked }) => tracked !== true && !neverMarked.has(edit)) ? unmarkedNotes(doc) : []
