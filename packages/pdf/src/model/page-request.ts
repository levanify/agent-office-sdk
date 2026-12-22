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

const prefix = 'pdf.render '
const invalid = () => refuse('invalid', 'Name a PDF page such as page 2, or supply a pdf.render page request')
export function pdfPageAt(place: string): PageRequest | Refusal {
  if (place.length > 2000) return invalid()
  if (/^page [1-9]\d*$/.test(place)) {
    const page = Number(place.slice(5))
    return Number.isSafeInteger(page) ? { page } : invalid()
  }
  if (!place.startsWith(prefix)) return invalid()
  try {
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
