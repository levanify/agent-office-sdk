import { taking, byDefault, readAs, refuse, type Refusal } from '@office/core'
import { Result, Schema } from 'effect'

export const Request = taking({
  intent: byDefault(Schema.Literals(['view', 'print']), 'view'),
  page: Schema.Int.check(Schema.isGreaterThan(0)),
  scale: byDefault(Schema.Finite.check(Schema.isGreaterThan(0), Schema.isLessThanOrEqualTo(16)), 1),
  region: Schema.optional(
    taking({
      x: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0)),
      y: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0)),
      width: Schema.Finite.check(Schema.isGreaterThan(0)),
      height: Schema.Finite.check(Schema.isGreaterThan(0)),
    }),
  ),
})
export type PageRequest = typeof Request.Encoded

export const Thumbnail = taking({
  page: Schema.Int.check(Schema.isGreaterThan(0)),
  size: Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(512)),
})
export type Thumbnail = typeof Thumbnail.Type

const prefix = 'pdf.render '
const preview = 'pdf.thumbnails '
const invalid = () => refuse('invalid', 'Name a PDF page such as page 2, or supply a pdf.render page request')
export function pdfPageAt(place: string): PageRequest | Thumbnail | Refusal {
  if (place.length > 2000) return invalid()
  if (/^page [1-9]\d*$/.test(place)) {
    const page = Number(place.slice(5))
    return Number.isSafeInteger(page) ? { page } : invalid()
  }
  const isPreview = place.startsWith(preview)
  if (!isPreview && !place.startsWith(prefix)) return invalid()
  const given = readAs(Schema.fromJsonString(Schema.Unknown), place.slice(isPreview ? preview.length : prefix.length))
  if (Result.isFailure(given)) return invalid()
  const parsed = readAs(isPreview ? Thumbnail : Request, given.success)
  if (Result.isSuccess(parsed)) return parsed.success
  return isPreview ? refuse('invalid', 'Choose a PDF page and a preview size from 1 to 512 pixels') : invalid()
}

export function pdfRender(input: PageRequest): { readonly what: 'picture'; readonly place: string } | Refusal {
  const parsed = readAs(Request, input)
  return Result.isSuccess(parsed) ? { what: 'picture', place: prefix + JSON.stringify(parsed.success) } : invalid()
}

export function pdfThumbnail(input: Thumbnail): { readonly what: 'picture'; readonly place: string } | Refusal {
  const parsed = readAs(Thumbnail, input)
  return Result.isSuccess(parsed)
    ? { what: 'picture', place: preview + JSON.stringify(parsed.success) }
    : refuse('invalid', 'Choose a PDF page and a preview size from 1 to 512 pixels')
}
