import { z } from 'zod'
import { giving } from './action.ts'
import { localCell } from './sheet-address.ts'

function fromOrigin({ origin, range }: { readonly origin: string; readonly range: string }): boolean {
  if (range === origin) return true
  const [first, last, ...extra] = range.split(':')
  if (first !== origin || last === undefined || extra.length !== 0 || !localCell.safeParse(last).success) return false
  const left = origin.replace(/\d+$/, ''),
    right = last.replace(/\d+$/, '')
  return (
    (left.length < right.length || (left.length === right.length && left <= right)) &&
    Number(origin.slice(left.length)) <= Number(last.slice(right.length))
  )
}
export const fixedArray = giving({ origin: localCell, range: z.string().max(21) })
  .refine(fromOrigin)
  .optional()
  .describe('Entire fixed formula range and top-left cell on this sheet. Replace or clear the whole range together.')
