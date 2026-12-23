import {
  isRefusal,
  refuse,
  type OfficeActionClient,
  type PreparedAction,
  type Refusal,
  type actions,
} from '@office/core'
import { z } from 'zod'
import { quotedSheet, readSpot, writeBox } from '../model/address.ts'

const inputName = z.string().regex(/^[a-zA-Z][a-zA-Z0-9_]{0,63}$/u)
const value = z.union([z.number(), z.boolean(), z.string().max(2000), z.null()])
const report = z
  .strictObject({
    id: z.string().min(1).max(200),
    revision: z.int().nonnegative(),
    changeId: z.string().min(1).max(100),
    mode: z.enum(['preview', 'apply']),
    recipe: z
      .array(z.strictObject({ input: inputName, at: z.string().min(1).max(2000) }).readonly())
      .min(1)
      .max(64)
      .readonly(),
    inputs: z.record(inputName, value).readonly(),
  })
  .readonly()
export type WorkbookReport = z.output<typeof report>
type Outcome = z.output<typeof actions.edit.reply> | Refusal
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
  const parsed = report.safeParse(input)
  if (!parsed.success)
    return refuse('invalid', 'Provide a workbook, revision, change ID and 1 to 64 named scalar inputs')
  const { id, mode, revision, changeId } = parsed.data
  const edits = changes(parsed.data)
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
