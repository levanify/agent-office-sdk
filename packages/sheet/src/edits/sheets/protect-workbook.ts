import { taking, defineEdit, placeFrom, record, refuse, type Refusal } from '@office/core'
import { Schema } from 'effect'
import type { Workbook } from '../../model/open-workbook.ts'
import { Structure, tabActions, type WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

const Stored = record({ structure: Schema.NullOr(Structure) })
export const protectWorkbook = defineEdit<WorkbookReader, Workbook>()({
  name: 'protectWorkbook',
  version: 1,
  role: 'editor',
  says: 'Protect tabs. Excel locks every tab action',
  input: taking({
    on: Schema.Boolean,
    allowed: Schema.optional(Schema.Array(Schema.Literals(tabActions)).check(Schema.isMaxLength(tabActions.length))),
  }),
  stored: Stored,
  refuses: ['not_allowed'],
  resolve: (_book, { on, allowed = [] }): typeof Stored.Type | Refusal<'invalid'> => {
    if (!on && allowed.length > 0) return refuse('invalid', 'Give allowed actions only when protecting the workbook')
    if (new Set(allowed).size !== allowed.length) return refuse('invalid', 'Give each allowed action once')
    return { structure: on ? { allowed } : null }
  },
  check: (book) =>
    book.structure?.managed === true
      ? refuse('not_allowed', 'Ask the workbook owner to change this protection in Excel')
      : undefined,
  touches: () => [{ writes: placeFrom('structure'), what: 'content' }],
  apply: (book, { structure }) => undoable(book, (to) => to.structure(structure)),
  example: { on: true, allowed: ['move'] },
})
