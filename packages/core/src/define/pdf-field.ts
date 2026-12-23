import { z } from 'zod'
import { giving } from './action.ts'

const widget = giving({
  id: z.string().regex(/^[1-9][0-9]{0,4} 0 R$/),
  page: z.int().positive(),
  tab: z.int().positive().max(4096),
  framed: z.boolean().optional(),
  pageId: z.string().regex(/^[1-9][0-9]{0,4} 0 R$/),
  left: z.number(),
  bottom: z.number(),
  right: z.number(),
  top: z.number(),
  on: z.string().min(1).max(64).optional(),
})
export const pdfField = giving({
  fieldId: z.string().regex(/^f_[1-9][0-9]{0,4}g0R$/),
  name: z.string().min(1).max(200),
  kind: z.enum(['text', 'checkbox', 'radio', 'choice']),
  readOnly: z.boolean(),
  required: z.boolean(),
  maxLength: z.int().positive().max(200),
  value: z.union([z.string().max(200), z.boolean()]),
  options: z.array(z.string().min(1).max(200)).max(128).readonly(),
  widgets: z.array(widget).min(1).max(128).readonly(),
})
