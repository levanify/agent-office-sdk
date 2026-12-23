import { z } from 'zod'
import { giving, taking } from './action.ts'
import { subtotal } from './record-group.ts'

export const dashboardLayout = taking({
  widgets: z
    .array(z.enum(['metric', 'bars']))
    .min(1)
    .max(2)
    .readonly(),
  offset: z.int().nonnegative().optional(),
  limit: z.int().min(1).max(500).optional(),
}).refine(
  ({ widgets, offset, limit }) =>
    new Set(widgets).size === widgets.length &&
    (widgets.includes('bars') || (offset === undefined && limit === undefined)),
)
export type DashboardLayout = Readonly<z.infer<typeof dashboardLayout>>
const totals = {
  count: z.int().nonnegative(),
  seconds: z.int().nonnegative().optional(),
  elapsed: z.string().optional(),
}
const bucket = giving({
  path: z
    .array(giving({ field: subtotal.shape.field, key: subtotal.shape.key }))
    .min(1)
    .max(32)
    .readonly(),
  ...totals,
})
export type RecordBar = Readonly<z.infer<typeof bucket>>
const bars = giving({
  kind: z.literal('bars'),
  offset: z.int().nonnegative(),
  total: z.int().nonnegative(),
  items: z.array(bucket).max(500).readonly(),
})
const metric = giving({ kind: z.literal('metric'), ...totals })
export const recordDashboard = giving({
  widgets: z
    .array(z.union([bars, metric]))
    .min(1)
    .max(2)
    .readonly(),
}).describe('Preview, may change. Totals and bars of a Contact table.')
export type RecordDashboard = Readonly<z.infer<typeof recordDashboard>>
