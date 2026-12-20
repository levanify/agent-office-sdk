import { defineEdit, placeFrom, record, refuse } from '@office/core'
import { z } from 'zod'
import type { Workbook } from '../../model/open-workbook.ts'
import { Structure, tabActions, type WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

export const protectWorkbook = defineEdit<WorkbookReader, Workbook>()({
  name: 'protectWorkbook', version: 1, role: 'editor', says: 'Protect tabs. Excel locks every tab action',
  input: z.strictObject({ on: z.boolean(), allowed: z.array(z.enum(tabActions)).max(tabActions.length).optional() }),
  stored: record({ structure: Structure.nullable() }),
  refuses: ['not_allowed'],
  resolve: (_book, { on, allowed = [] }) => {
    if (!on && allowed.length > 0) return refuse('invalid', 'Give allowed actions only when protecting the workbook')
    if (new Set(allowed).size !== allowed.length) return refuse('invalid', 'Give each allowed action once')
    return { structure: on ? { allowed } : null }
  },
  check: (book) => book.structure?.managed === true ? refuse('not_allowed', 'Ask the workbook owner to change this protection in Excel') : undefined,
  touches: () => [{ writes: placeFrom('structure'), what: 'content' }],
  apply: (book, { structure }) => undoable(book, (to) => to.structure(structure)),
  example: { on: true, allowed: ['move'] },
})
