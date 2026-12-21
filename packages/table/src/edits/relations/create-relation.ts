import { defineEdit, record, refuse } from '@office/core'
import { z } from 'zod'
import { defineRelation } from '../../model/link-change.ts'
import type { Base, BaseReader } from '../../model/records.ts'
import { relationChange } from '../undo/restore-links.ts'

export const createRelation = defineEdit<BaseReader, Base>()({
  ...relationChange, name: 'createRelation', role: 'editor', says: 'Define a relationship between tables in this base',
  stored: defineRelation, input: record({ sourceTable: z.string(), targetTable: z.string(), label: z.string() }),
  example: { sourceTable: 't_1', targetTable: 't_2', label: 'Tasks' },
  resolve: (_state, input, context) => {
    const id = 'l_' + context.ids.next().replace(/[^a-zA-Z0-9]/g, '')
    const result = defineRelation.safeParse({ kind: 'create', spec: { ...input, id } })
    return result.success ? result.data : refuse('invalid', 'Choose two distinct table IDs and a nonempty label')
  },
})
