import { z } from 'zod'
import { localCell } from './sheet-address.ts'

const cell = /^\$?[A-Z]{1,3}\$?[1-9]\d{0,6}$/
const column = /^\$?[A-Z]{1,3}$/
const row = /^\$?[1-9]\d{0,6}$/
function direct(address: string): boolean {
  const [first, last, ...rest] = address.split(':')
  if (first === undefined || rest.length > 0) return false
  const bounded = (text: string) => localCell.safeParse(text.replaceAll('$', '')).success
  if (last === undefined) return cell.test(first) && bounded(first)
  if (column.test(first) && column.test(last)) return bounded(first + '1') && bounded(last + '1')
  if (row.test(first) && row.test(last)) return bounded('A' + first) && bounded('A' + last)
  return cell.test(first) && cell.test(last) && bounded(first) && bounded(last)
}
const sheet = z.string().min(1).max(31)
const word = z.string().min(1).max(300)
export const namedFunction = z
  .strictObject({
    name: word,
    parameters: z.array(word).max(254),
    sheet: sheet.optional(),
    parts: z
      .array(
        z.union([z.string().min(1).max(8000), z.strictObject({ sheet, address: z.string().max(25).refine(direct) })]),
      )
      .min(1)
      .max(8000),
  })
  .optional()
  .describe(
    'Portable named LAMBDA. Map each reference and optional local scope to a destination sheet. Join parts after = and use setName with onConflict refuse unless replacement is intended.',
  )
