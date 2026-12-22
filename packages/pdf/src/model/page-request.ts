import { refuse, type Refusal } from '@office/core'
import { z } from 'zod'

export const Request = z.strictObject({
  intent: z.enum(['view', 'print']).default('view'),
  page: z.int().positive(),
  scale: z.number().positive().max(16).default(1),
  region: z
    .strictObject({
      x: z.number().nonnegative(),
      y: z.number().nonnegative(),
      width: z.number().positive(),
      height: z.number().positive(),
    })
    .optional(),
})
export type PageRequest = z.input<typeof Request>

export const Thumbnail = z.strictObject({ page: z.int().positive(), size: z.int().min(1).max(512) })
export type Thumbnail = z.infer<typeof Thumbnail>

const prefix = 'pdf.render '
const preview = 'pdf.thumbnails '
const invalid = () => refuse('invalid', 'Name a PDF page such as page 2, or supply a pdf.render page request')
export function pdfPageAt(place: string): PageRequest | Thumbnail | Refusal {
  if (place.length > 2000) return invalid()
  if (/^page [1-9]\d*$/.test(place)) {
    const page = Number(place.slice(5))
    return Number.isSafeInteger(page) ? { page } : invalid()
  }
  try {
    if (place.startsWith(preview)) {
      const parsed = Thumbnail.safeParse(JSON.parse(place.slice(preview.length)))
      return parsed.success
        ? parsed.data
        : refuse('invalid', 'Choose a PDF page and a preview size from 1 to 512 pixels')
    }
    if (!place.startsWith(prefix)) return invalid()
    const parsed = Request.safeParse(JSON.parse(place.slice(prefix.length)))
    return parsed.success ? parsed.data : invalid()
  } catch (error) {
    if (error instanceof SyntaxError) return invalid()
    throw error
  }
}

export function pdfRender(input: PageRequest): { readonly what: 'picture'; readonly place: string } | Refusal {
  const parsed = Request.safeParse(input)
  return parsed.success ? { what: 'picture', place: prefix + JSON.stringify(parsed.data) } : invalid()
}

export function pdfThumbnail(input: Thumbnail): { readonly what: 'picture'; readonly place: string } | Refusal {
  const parsed = Thumbnail.safeParse(input)
  return parsed.success
    ? { what: 'picture', place: preview + JSON.stringify(parsed.data) }
    : refuse('invalid', 'Choose a PDF page and a preview size from 1 to 512 pixels')
}
