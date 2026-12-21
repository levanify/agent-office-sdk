import { defineEdit, listOf, record, refuse } from '@office/core'
import { z } from 'zod'
import { binding } from '../../model/binding.ts'
import type { Board, BoardReader } from '../../model/frame.ts'
import { rebind } from '../../model/frame-change.ts'
import { objectId } from '../../model/spatial-index.ts'
import { frameChange } from '../undo/restore-frame.ts'

const input = record({
  source: z.string(), table: z.string(), group: z.string(), order: z.string(), measure: z.string().nullable(), fields: listOf(z.string()),
})

export const bindRecords = defineEdit<BoardReader, Board>()({
  ...frameChange, name: 'bindRecords', role: 'editor', says: 'Attach or remove a record view on a frame',
  input: record({ id: z.string(), binding: input.nullable() }), stored: rebind,
  example: { id: 'b_1', binding: { source: 'a_A', table: 't_1', group: 'f_1', order: 'f_2', measure: null, fields: ['f_1'] } },
  resolve: (state, request) => {
    const id = objectId.safeParse(request.id), next = binding.nullable().safeParse(request.binding)
    if (!id.success || !next.success) return refuse('invalid', 'Choose a record source, distinct status and rank, and up to 64 distinct fields')
    const item = state.frames.get(id.data)
    if (item === undefined) return refuse('deleted', 'Choose an existing frame')
    return rebind.parse({ kind: 'binding', id: item.id, before: item.binding ?? null, after: next.data })
  },
})
