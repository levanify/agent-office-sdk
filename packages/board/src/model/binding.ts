import { ArtifactId, lastingId, record } from '@office/core'
import { z } from 'zod'

const table = lastingId('Table', 't_')
const field = lastingId('Field', 'f_')
export const binding = record({
  source: ArtifactId, table, group: field, order: field, measure: field.nullable(),
  fields: z.array(field).min(1).max(64).readonly(),
}).refine(item => new Set(item.fields).size === item.fields.length && item.group !== item.order &&
  item.measure !== item.group && item.measure !== item.order)
export type Binding = z.output<typeof binding>
