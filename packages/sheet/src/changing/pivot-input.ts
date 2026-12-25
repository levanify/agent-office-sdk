import { z } from 'zod'
import { aggregations, pivotGrouping, pivotLayouts, pivotScopes } from '../model/sheet-parts.ts'
import { CellAddress } from './inputs.ts'
import { windowOfDates } from './pivot-window.ts'

const calculation = z.strictObject({
  name: z.string().trim().min(1).max(255),
  scope: z
    .enum(pivotScopes)
    .describe('row calculates before aggregation. group aggregates each field before calculating each subtotal'),
  formula: z.string().min(1).max(4096).describe('Arithmetic over source columns, for example ([Sales]-[Cost])/[Sales]'),
})
const heading = z.string().min(1).max(255),
  field = heading.optional()
const valueField = z.strictObject({
  field: heading,
  aggregate: z.enum(aggregations).optional(),
  name: z.string().trim().min(1).max(255).optional(),
})
const selection = z
  .strictObject({
    field: z.string().min(1).max(255),
    members: z
      .array(z.union([z.string().max(32767), z.number(), z.boolean(), z.null()]))
      .min(1)
      .max(1000),
  })
  .nullable()
  .optional()
export const PivotInput = z.strictObject({
  ...pivotGrouping,
  chart: z
    .string()
    .min(1)
    .max(2000)
    .nullable()
    .optional()
    .describe('Bind an existing chart by name or ID to the pivot body. Set null to detach it'),
  expression: calculation.nullable().optional(),
  filtersFrom: CellAddress.nullable().optional(),
  dateWindow: windowOfDates.nullable().optional(),
  filter: selection,
  at: CellAddress,
  moveTo: CellAddress.optional(),
  source: field,
  rows: z.union([heading, z.array(heading).min(1).max(5)]).optional(),
  columns: heading.nullable().optional().describe('null leaves the columns out'),
  values: z
    .union([
      heading,
      valueField,
      z
        .array(z.union([heading, valueField]))
        .min(1)
        .max(12),
    ])
    .optional()
    .describe('One field or several, each with its own aggregate and name'),
  layout: z.enum(pivotLayouts).nullable().optional().describe('compact puts all row fields in one column'),
  aggregate: z.enum(aggregations).optional(),
  remove: z.boolean().optional(),
})
