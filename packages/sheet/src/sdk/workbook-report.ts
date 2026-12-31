import {
  named,
  taking,
  readAs,
  isRefusal,
  refuse,
  type OfficeActionClient,
  type PreparedAction,
  type Refusal,
  type actions,
} from '@office/core'
import { Result, Schema } from 'effect'
import { quotedSheet, readSpot, writeBox } from '../model/address.ts'

const inputName = Schema.String.check(Schema.isPattern(/^[a-zA-Z][a-zA-Z0-9_]{0,63}$/u))
const value = Schema.Union([Schema.Finite, Schema.Boolean, Schema.String.check(Schema.isMaxLength(2000)), Schema.Null])
const report = taking({
  id: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(200)),
  revision: Schema.Natural,
  changeId: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(100)),
  mode: Schema.Literals(['preview', 'apply']),
  recipe: Schema.Array(
    taking({ input: inputName, at: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(2000)) }),
  ).check(Schema.isMinLength(1), Schema.isMaxLength(64)),
  inputs: named(inputName, value),
})
export type WorkbookReport = typeof report.Type
type Outcome = typeof actions.edit.reply.Type | Refusal
type Prepared = PreparedAction<Outcome> | Refusal

function changes({ recipe, inputs }: WorkbookReport) {
  const names = new Set<string>(),
    destinations = new Set<string>()
  const cells = []
  for (const { input, at } of recipe) {
    const spot = readSpot(at)
    if (
      spot?.whole !== 'cells' ||
      spot.sheet === undefined ||
      spot.sheet.length === 0 ||
      spot.box === undefined ||
      spot.box.fromRow !== spot.box.toRow ||
      spot.box.fromColumn !== spot.box.toColumn ||
      !/^\$?[a-zA-Z]{1,3}\$?[1-9]\d{0,6}$/u.test(at.slice(at.lastIndexOf('!') + 1))
    )
      return refuse('invalid', 'Use one named worksheet cell for each input')
    const address = quotedSheet(spot.sheet) + '!' + writeBox(spot.box)
    const key = address.toUpperCase()
    if (destinations.has(key) || names.has(input))
      return refuse('invalid', 'Use each report input and destination once')
    names.add(input)
    destinations.add(key)
    const supplied = inputs[input]
    if (!Object.hasOwn(inputs, input) || supplied === undefined)
      return refuse('invalid', 'Supply a value for each report input')
    const cell = typeof supplied === 'string' ? { kind: 'text', text: supplied } : supplied
    cells.push({ edit: 'setCells', at: address, values: [[cell]], validate: true })
  }
  if (Object.keys(inputs).length !== names.size)
    return refuse('invalid', 'Remove values that are absent from the recipe')
  return [...cells, { edit: 'recalculate' }]
}
export async function prepareReport(client: OfficeActionClient, input: WorkbookReport): Promise<Prepared> {
  const parsed = readAs(report, input)
  if (Result.isFailure(parsed))
    return refuse('invalid', 'Provide a workbook, revision, change ID and 1 to 64 named scalar inputs')
  const { id, mode, revision, changeId } = parsed.success
  const edits = changes(parsed.success)
  if (isRefusal(edits)) return edits
  const access = await client.act('fetch', { id, what: 'capabilities', limit: 500 })
  if (isRefusal(access)) return access
  if (access.type !== 'spreadsheet') return refuse('invalid', 'Choose a workbook to run this report')
  for (const operation of ['spreadsheet.setCells', 'spreadsheet.recalculate']) {
    const found = access.operations?.find((item) => item.id === operation)
    if (found === undefined) return refuse('unsupported', 'The workbook host does not support ' + operation)
    if (found.permission !== 'allowed')
      return refuse('not_allowed', 'This report requires permission to edit and recalculate the workbook')
  }
  if (access.revision !== revision)
    return refuse('changed_since', 'Read the latest workbook before preparing another report')
  return client.prepare('edit', {
    id,
    edits,
    changeId,
    baseRevision: revision,
    request: access.request,
    seen: [access.seen],
    ...(mode === 'preview' ? { draft: 'new' } : { exactRevision: true }),
  })
}
