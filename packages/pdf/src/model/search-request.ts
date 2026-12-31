import { taking, readAs, refuse, type Refusal } from '@office/core'
import { Result, Schema } from 'effect'
const page = Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(10000))
const range = taking({ first: page, last: page }).check(Schema.makeFilter(({ first, last }) => first <= last))
const query = Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(256), Schema.isPattern(/^[ -~]+$/))
const options = taking({ caseSensitive: Schema.Boolean })
const request = taking({ query, pageRange: Schema.optional(range), options: Schema.optional(options) })
export type SearchRequest = typeof request.Encoded
const prefix = 'pdf.search '
const invalid = () => refuse('invalid', 'Use printable text up to 256 characters and an inclusive PDF page range')
export function pdfSearch(input: SearchRequest): { readonly what: 'object'; readonly place: string } | Refusal {
  const parsed = readAs(request, input)
  return Result.isSuccess(parsed) ? { what: 'object', place: prefix + JSON.stringify(parsed.success) } : invalid()
}
export function searchAt(place: string) {
  if (!place.startsWith(prefix) || place.length > 2000) return invalid()
  try {
    const parsed = readAs(request, JSON.parse(place.slice(prefix.length)))
    if (Result.isFailure(parsed)) return invalid()
    const { query, pageRange, options } = parsed.success
    return { query, ...pageRange, ...options }
  } catch (reason) {
    if (reason instanceof SyntaxError) return invalid()
    throw reason
  }
}
