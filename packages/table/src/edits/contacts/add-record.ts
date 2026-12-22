import { defineEdit } from '@office/core'
import { add, newRow } from '../../model/record-change.ts'
import { type Base, type BaseReader } from '../../model/records.ts'
import { addRecord as fullRecord, recordInput } from '../records/add-record.ts'
import { recordChange } from '../undo/restore-record.ts'

export const addRecord = defineEdit<BaseReader, Base>()({
  ...recordChange,
  name: 'addRecord',
  role: fullRecord.role,
  says: fullRecord.says,
  stored: add.describe('A contact row without outline placement').refine(({ row }) => row.placement === undefined),
  ...recordInput,
  resolve: (state, input, context) => newRow(state, input.table, input.values, context),
})
