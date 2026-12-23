import { z } from 'zod'
import { giving } from './action.ts'
import { id } from './fields.ts'
export const fieldChange = giving({
  edit: z.literal('setField'),
  table: id,
  field: id,
  record: id,
  display: z.string().nullable(),
})
