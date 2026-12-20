import { defineEdit, record } from '@office/core'
import { z } from 'zod'
import { arrange } from '../../model/outline.ts'
import type { Base, BaseReader } from '../../model/records.ts'
import { outlineEdit } from '../undo/restore-outline.ts'

export const moveRecord = defineEdit<BaseReader, Base>()({
  ...outlineEdit, name: 'moveRecord', role: 'editor', says: 'Move a subtree to a sibling position',
  input: record({ table: z.string(), record: z.string(), parent: z.string().nullable(), position: z.int().nonnegative() }),
  example: { table: 't_1', record: 'r_3', parent: 'r_2', position: 0 },
  resolve: (state, input) => arrange(state, input.table, input.record, input),
})
