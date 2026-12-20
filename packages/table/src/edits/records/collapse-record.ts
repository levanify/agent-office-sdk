import { defineEdit, record } from '@office/core'
import { z } from 'zod'
import { arrange } from '../../model/outline.ts'
import type { Base, BaseReader } from '../../model/records.ts'
import { outlineEdit } from '../undo/restore-outline.ts'

export const collapseRecord = defineEdit<BaseReader, Base>()({
  ...outlineEdit, name: 'collapseRecord', role: 'editor', says: 'Collapse or expand one outline branch',
  input: record({ table: z.string(), record: z.string(), collapsed: z.boolean() }),
  example: { table: 't_1', record: 'r_2', collapsed: true },
  resolve: (state, input) => arrange(state, input.table, input.record, input),
})
