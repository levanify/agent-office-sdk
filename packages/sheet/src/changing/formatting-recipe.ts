import { refuse, type RawEdit, type Refusal } from '@office/core'
import { z } from 'zod'
import { quotedSheet, readSpot, writeBox, type Box } from '../model/address.ts'
import { shifted, cellsIn } from '../model/boxes.ts'
import { mostRows, mostColumns } from '../model/ids.ts'
import { CellAddress, RangeAddress } from './inputs.ts'
import { StyleInput, whyNotFormat } from './style-input.ts'

export const formattingLimit = 50_000
const visual = z.strictObject({
  font: StyleInput.shape.font,
  fill: StyleInput.shape.fill,
  borders: StyleInput.shape.borders,
  numberFormat: StyleInput.shape.numberFormat,
  alignment: StyleInput.shape.alignment,
  edit: z.literal('setStyle'),
  range: RangeAddress,
})
const step = visual.extend({
  range: z
    .string()
    .max(23)
    .regex(/^[A-Z]{1,3}[1-9]\d{0,6}(:[A-Z]{1,3}[1-9]\d{0,6})?$/u)
    .describe('Relative cells. A1 refers to the target cell.'),
})
export const replayInput = z.strictObject({
  action: z.literal('replay'),
  steps: z
    .array(step)
    .min(1)
    .max(64)
    .describe('Ordered visual formatting steps covering at most 50,000 cells in total.'),
  parameters: z.strictObject({ target: CellAddress }),
})
export type FormattingStep = z.infer<typeof step>
type Invalid = Refusal<'invalid'>
const acceptable = (box: Box, total: number): Invalid | undefined => {
  if (box.toRow > mostRows || box.toColumn > mostColumns)
    return refuse('invalid', 'A recorded format would fall outside the sheet')
  if (total > formattingLimit || box.toColumn - box.fromColumn + 1 === mostColumns)
    return refuse('invalid', 'Use at most 50,000 cells in total and select individual cells instead of entire rows')
  return undefined
}
function whyEmpty({ edit: _edit, range: _range, ...style }: FormattingStep): Invalid | undefined {
  if (
    !Object.values(style).some(
      (value) => value !== undefined && (value === null || typeof value !== 'object' || Object.keys(value).length > 0),
    )
  )
    return refuse('invalid', 'Choose a visual format for each step')
  return typeof style.numberFormat === 'string' ? whyNotFormat(style.numberFormat) : undefined
}
export function captureFormatting(edits: readonly RawEdit[]): FormattingStep[] | Invalid {
  if (edits.length === 0 || edits.length > 64) return refuse('invalid', 'Record one through 64 formatting steps')
  const found: { readonly step: FormattingStep; readonly box: Box }[] = []
  let top = mostRows,
    left = mostColumns,
    total = 0,
    sheet: string | undefined
  for (const edit of edits) {
    const parsed = visual.safeParse(edit)
    if (!parsed.success)
      return refuse('invalid', 'Record only visual setStyle changes. Leave out locks and formula visibility')
    const spot = readSpot(parsed.data.range)
    if (
      spot?.whole !== 'cells' ||
      spot.box === undefined ||
      spot.sheet === undefined ||
      spot.sheet.length === 0 ||
      (sheet !== undefined && sheet !== spot.sheet)
    )
      return refuse('invalid', 'Record cell ranges on one named sheet')
    sheet = spot.sheet
    const { box } = spot
    total += cellsIn(box)
    const why = acceptable(box, total) ?? whyEmpty(parsed.data)
    if (why !== undefined) return why
    top = Math.min(top, box.fromRow)
    left = Math.min(left, box.fromColumn)
    found.push({ step: parsed.data, box })
  }
  return found.map(({ step, box }) => ({ ...step, range: writeBox(shifted(box, 1 - top, 1 - left)) }))
}
export function inspectFormatting(steps: unknown, target: string): FormattingStep[] | Invalid {
  const parsed = replayInput.safeParse({ action: 'replay', steps, parameters: { target } })
  if (!parsed.success)
    return refuse('invalid', 'Provide one through 64 relative visual formatting steps and a target cell')
  const at = readSpot(target)
  if (
    at?.whole !== 'cells' ||
    at.box === undefined ||
    at.sheet === undefined ||
    at.sheet.length === 0 ||
    cellsIn(at.box) !== 1
  )
    return refuse('invalid', 'Choose one target cell on a named worksheet')
  const operations: FormattingStep[] = []
  let total = 0
  for (const item of parsed.data.steps) {
    const area = readSpot(item.range)?.box
    if (area === undefined) return refuse('invalid', 'A recorded step needs a relative cell range such as A1:B3')
    const box = shifted(area, at.box.fromRow - 1, at.box.fromColumn - 1)
    total += cellsIn(box)
    const why = acceptable(box, total) ?? whyEmpty(item)
    if (why !== undefined) return why
    operations.push({ ...item, range: quotedSheet(at.sheet) + '!' + writeBox(box) })
  }
  return operations
}
