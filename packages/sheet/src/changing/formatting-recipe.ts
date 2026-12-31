import { taking, readAs, refuse, type RawEdit, type Refusal } from '@office/core'
import { Result, Schema } from 'effect'
import { quotedSheet, readSpot, writeBox, type Box } from '../model/address.ts'
import { shifted, cellsIn } from '../model/boxes.ts'
import { mostRows, mostColumns } from '../model/ids.ts'
import { CellAddress, RangeAddress } from './inputs.ts'
import { StyleInput, whyNotFormat } from './style-input.ts'

export const formattingLimit = 50_000
const visual = taking({
  font: StyleInput.fields.font,
  fill: StyleInput.fields.fill,
  borders: StyleInput.fields.borders,
  numberFormat: StyleInput.fields.numberFormat,
  alignment: StyleInput.fields.alignment,
  edit: Schema.Literal('setStyle'),
  range: RangeAddress,
})
const step = taking({
  ...visual.fields,
  range: Schema.String.check(
    Schema.isMaxLength(23),
    Schema.isPattern(/^[A-Z]{1,3}[1-9]\d{0,6}(:[A-Z]{1,3}[1-9]\d{0,6})?$/u),
  ).annotate({ description: 'Relative cells. A1 refers to the target cell.' }),
})
export const replayInput = taking({
  action: Schema.Literal('replay'),
  steps: Schema.Array(step)
    .check(Schema.isMinLength(1), Schema.isMaxLength(64))
    .annotate({ description: 'Ordered visual formatting steps covering at most 50,000 cells in total.' }),
  parameters: taking({ target: CellAddress }),
})
export type FormattingStep = typeof step.Type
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
    const parsed = readAs(visual, edit)
    if (Result.isFailure(parsed))
      return refuse('invalid', 'Record only visual setStyle changes. Leave out locks and formula visibility')
    const spot = readSpot(parsed.success.range)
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
    const why = acceptable(box, total) ?? whyEmpty(parsed.success)
    if (why !== undefined) return why
    top = Math.min(top, box.fromRow)
    left = Math.min(left, box.fromColumn)
    found.push({ step: parsed.success, box })
  }
  return found.map(({ step, box }) => ({ ...step, range: writeBox(shifted(box, 1 - top, 1 - left)) }))
}
export function inspectFormatting(steps: unknown, target: string): FormattingStep[] | Invalid {
  const parsed = readAs(replayInput, { action: 'replay', steps, parameters: { target } })
  if (Result.isFailure(parsed))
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
  for (const item of parsed.success.steps) {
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
