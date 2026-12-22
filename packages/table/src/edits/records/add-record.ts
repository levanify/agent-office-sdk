import { defineEdit } from '@office/core'
import { z } from 'zod'
import { add, answerList, newRow } from '../../model/record-change.ts'
import { type Base, type BaseReader } from '../../model/records.ts'
import { recordChange } from '../undo/restore-record.ts'

export const recordInput = Object.freeze({
  input: z.strictObject({ table: z.string(), values: answerList }),
  example: { table: 't_1', values: [{ field: 'f_1', display: 'team@example.org' }] } as const,
})
export const addRecord = defineEdit<BaseReader, Base>()({
  ...recordChange,
  name: 'addRecord',
  role: 'editor',
  says: 'Add a record with values keyed by field ID',
  stored: add,
  ...recordInput,
  resolve: (state, input, context) => newRow(state, input.table, input.values, context),
})
