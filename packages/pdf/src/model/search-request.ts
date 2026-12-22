import { refuse, type Refusal } from '@office/core'
import { z } from 'zod'
const page = z.int().min(1).max(10000)
const range = z.strictObject({ first: page, last: page }).refine(({ first, last }) => first <= last)
const query = z
  .string()
  .min(1)
  .max(256)
  .regex(/^[ -~]+$/)
const options = z.strictObject({ caseSensitive: z.boolean() })
const request = z.strictObject({ query, pageRange: range.optional(), options: options.optional() })
export type SearchRequest = z.input<typeof request>
const prefix = 'pdf.search '
const invalid = () => refuse('invalid', 'Use printable text up to 256 characters and an inclusive PDF page range')
export function pdfSearch(input: SearchRequest): { readonly what: 'object'; readonly place: string } | Refusal {
  const parsed = request.safeParse(input)
  return parsed.success ? { what: 'object', place: prefix + JSON.stringify(parsed.data) } : invalid()
}
export function searchAt(place: string) {
  if (!place.startsWith(prefix) || place.length > 2000) return invalid()
  try {
    const parsed = request.safeParse(JSON.parse(place.slice(prefix.length)))
    if (!parsed.success) return invalid()
    const { query, pageRange, options } = parsed.data
    return { query, ...pageRange, ...options }
  } catch (reason) {
    if (reason instanceof SyntaxError) return invalid()
    throw reason
  }
}
