import { Amount, record } from '@office/core'
import { z } from 'zod'
import { Target } from './outline.ts'

const side = z.int().min(1).max(14400)
const rotation = z.literal([0, 90, 180, 270])
const fields = z.strictObject({
  after: z
    .string()
    .regex(/^[1-9][0-9]{0,4} 0 R$/)
    .nullable(),
  size: z.strictObject({ width: side, height: side }),
  rotation,
})
export const Insertion = fields.readonly()
export const PageCommand = fields.extend({ edit: z.literal('insertPage') })
export const InsertPage = fields.extend({ revision: z.int().nonnegative() }).readonly()
export type InsertPage = z.input<typeof InsertPage>
export const PageUpdate = record({
  id: Target,
  after: Target.nullable(),
  width: z.pipe(side, Amount),
  height: z.pipe(side, Amount),
  rotation: z.pipe(z.int().min(0).max(270).multipleOf(90), Amount),
  append: z.boolean(),
})
export type PageUpdate = z.infer<typeof PageUpdate>
export interface PageOrder {
  readonly targets: readonly PageUpdate['id'][]
  readonly next: PageUpdate['id']
  readonly supports: (change: PageUpdate) => boolean
  readonly apply: (change: PageUpdate) => void
}
export interface PageState {
  readonly pageOrder?: PageOrder
}
