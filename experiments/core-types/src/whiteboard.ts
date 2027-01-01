// A new artifact type, added without touching any other file. It reuses the shared text edit.
import { Schema } from 'effect'
import { defineEdit, defineType, lastingId, placeOf, record, undoWith, type Edit } from './core.ts'
import { setText, type HasText, type WritesText } from './draw.ts'

export const NoteId = lastingId('NoteId', 'n_')
export type NoteId = typeof NoteId.Type
type Colour = 'yellow' | 'pink'
export interface BoardReader extends HasText { readonly kind: 'whiteboard'; readonly colourOf: (note: NoteId) => Colour }
export interface BoardWriter extends BoardReader, WritesText { readonly setColour: (note: NoteId, colour: Colour) => Colour }

const shape = record({ note: NoteId, colour: Schema.Literals(['yellow', 'pink']) })
type NoteColour = typeof shape.Type
export const setNoteColour: Edit<BoardReader, BoardWriter, 'setNoteColour', NoteColour, NoteColour> = defineEdit<BoardReader, BoardWriter>()({
  name: 'setNoteColour', version: 1, role: 'editor', input: shape, stored: shape, refuses: [],
  resolve: (_state, input) => input, check: () => undefined,
  touches: (_state, edit) => [{ writes: placeOf(edit.note), what: 'format' }],
  apply: (state, edit) => undoWith(setNoteColour, { note: edit.note, colour: state.setColour(edit.note, edit.colour) }),
  example: { note: Schema.decodeUnknownSync(NoteId)('n_1'), colour: 'pink' },
})
export const whiteboard = defineType<BoardReader, BoardWriter>()({
  name: 'whiteboard', edits: [setNoteColour, setText], inverses: [],
  open: () => { throw new Error('not built') }, save: () => new Uint8Array(),
  overlaps: () => true,
})
