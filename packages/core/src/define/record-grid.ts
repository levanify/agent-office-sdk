import { scheduleWindow } from './record-schedule.ts'
import { recordKanban } from './record-kanban.ts'
import { z } from 'zod'
import { taking } from './action.ts'
import { dashboardLayout } from './record-dashboard.ts'
import { recordColor } from './record-highlight.ts'
import { recordDetail } from './record-detail.ts'
import { recordGroup } from './record-group.ts'
import { id } from './fields.ts'
export const recordOrder = z
  .array(taking({ field: id, direction: z.enum(['asc', 'desc']) }))
  .min(1)
  .max(64)
export type RecordOrder = Readonly<z.infer<typeof recordOrder>>

const mode = z.enum(['all', 'any'])
const condition = taking({ field: id, equals: z.union([z.string().max(32767), z.number(), z.boolean(), z.null()]) })
const group = taking({ mode, clauses: z.array(condition).min(1).max(64).readonly() })
export const recordFilter = taking({
  mode,
  clauses: z
    .array(z.union([condition, group]))
    .min(1)
    .max(64)
    .readonly(),
})
export type RecordFilter = Readonly<z.infer<typeof recordFilter>>
export const recordRules = z
  .array(taking({ when: recordFilter, color: recordColor }))
  .min(1)
  .max(64)
  .readonly()
export type RecordRules = z.infer<typeof recordRules>
export const recordGrid = taking({
  outline: z
    .literal(true)
    .optional()
    .describe(
      'With the outline provider use a table ID and visible columns alone. Read visible rows in branch order with record.outline parent, depth, sibling position, collapsed state and child count. Use moveRecord and collapseRecord when offered.',
    ),
  schedule: scheduleWindow
    .optional()
    .describe(
      'Use a table ID, visible start and end date fields and at most 366 inclusive days without other view settings. Return clipped recordSchedule entries in stable lanes. Editors can preview a move to a day or UTC instant. Submit the returned nonempty edits together with exactRevision true and this read’s revision, request and seen token.',
    ),
  kanban: recordKanban
    .optional()
    .describe(
      'Use a table ID, visible single choice group and decimal rank without other view settings. Return recordBoard lanes with total counts and current page IDs. For editors a move also plans edits without writing. Submit all nonempty edits together with exactRevision true and this read’s revision, request and seen token.',
    ),
  dashboard: dashboardLayout
    .optional()
    .describe(
      'Use recordGroup at a table ID. Get chart bars and totals from all filtered records at the returned revision. Offset and limit page leaf bars independently of rows. Default 100 bars, maximum 500.',
    ),
  rules: recordRules
    .optional()
    .describe(
      'Table rows only. Match conditions on visible columns in order. Return the first matching #RRGGBB color and its 1-based priority.',
    ),
  detail: recordDetail
    .optional()
    .describe(
      'For a single record address only. Use version 1 and distinct labeled sections with unique field IDs. Return only these fields in section order.',
    ),
  columns: z.array(id).min(1).max(256).readonly(),
  frozen: z.int().nonnegative().max(256),
})
export type RecordGrid = Readonly<z.infer<typeof recordGrid>>
export const recordReads = Object.freeze({
  recordGroup: recordGroup
    .optional()
    .describe(
      'Private records object read at a table ID. Group by visible dimensions in order. Supply a visible duration field for complete group sums in seconds and an optional unit for display.',
    ),

  recordFilter: recordFilter
    .optional()
    .describe(
      'Private records object read at the table ID. Match all or any clauses against normalized cell values. Use null for unset, Boolean for flag, number for rating and seconds, string for date, decimal, currency, choice IDs and text.',
    ),
  recordOrder: recordOrder
    .optional()
    .describe(
      'Private order for a records object read. Set place to the table ID. Supply distinct field IDs in order of precedence. Nulls sort last.',
    ),

  recordGrid: recordGrid
    .optional()
    .describe(
      'Private records object read. Use a table ID or record address as place, unique columns in display order and the number to freeze on the left. Repeat this view for each page.',
    ),
})
