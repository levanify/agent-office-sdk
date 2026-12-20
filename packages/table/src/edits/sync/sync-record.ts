import { defineEdit, isRefusal, record, refuse } from '@office/core'
import { z } from 'zod'
import { storedAssignment } from '../../model/contact.ts'
import { answerList } from '../../model/record-change.ts'
import { tableId, type Base, type BaseReader } from '../../model/records.ts'
import { checkSync, incoming, mapping, sourceKey } from '../../model/sync.ts'
import { syncChange } from '../undo/restore-sync.ts'

export const syncRecord = defineEdit<BaseReader, Base>()({
  ...syncChange, name: 'syncRecord', role: 'editor', says: 'Reconcile a source row by key and watermark',
  input: record({ source: z.string(), table: z.string(), key: z.string(), watermark: z.int().nonnegative(), values: answerList.nullable() }),
  example: { source: 'partner', table: 't_1', key: '7', watermark: 1, values: [{ field: 'f_1', display: 'Alpha' }] },
  check: checkSync,
  resolve: (state, input, context) => {
    const key = tableId.safeParse(input.table)
    if (!key.success) return refuse('invalid', 'Supply a table ID')
    const table = state.tables.get(key.data)
    if (table === undefined) return refuse('deleted', 'Choose an existing table')
    const prior = state.mappings.get(sourceKey(input.table, input.source, input.key))
    const id = prior?.id ?? 'r_' + context.ids.next().replace(/[^a-zA-Z0-9]/g, '')
    const cells = input.values === null ? null : table.schema.row(input.values)
    if (isRefusal(cells)) return refuse('invalid', cells.message)
    const remote = cells === null ? null : { id, values: cells.map(storedAssignment) }
    const result = mapping.safeParse({ table: input.table, source: input.source, key: input.key, watermark: input.watermark, id, remote })
    return result.success ? incoming(state, result.data) : refuse('invalid', 'Supply a valid source and external key')
  },
})
