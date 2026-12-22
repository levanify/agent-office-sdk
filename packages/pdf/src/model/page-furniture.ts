import type { BatesUpdate, Labels } from './bates.ts'
import type { Stamps, StampUpdate } from './watermark.ts'
import { Amount, lastingText, record, refuse, type Refusal } from '@office/core'
import { z } from 'zod'
import { dimensions, type PageSpace } from './page-space.ts'
const id = z.string().regex(/^[1-9][0-9]{0,4} 0 R$/)
const ids = z.array(id).min(1).max(1000).readonly()
export const PageSelection = z.union([z.literal('all'), ids])
const text = z
  .string()
  .max(120)
  .regex(/^[ -~]*$/)
const number = z.strictObject({ start: z.int().min(0).max(999990000), padding: z.int().min(1).max(9) })
const command = z.strictObject({ pages: PageSelection, header: text, footer: text, number })
export const Furniture = command.readonly()
export const FurnitureCommand = command.extend({ edit: z.literal('pageFurniture') })
export const PageFurniture = command.extend({ revision: z.int().nonnegative() })
export type PageFurniture = z.input<typeof PageFurniture>
const reference = lastingText('PageReference', 10, /^[1-9][0-9]{0,4} 0 R$/)
const label = lastingText('RunningLabel', 120, /^[ -~]*$/)
export const FurniturePages = z.union([z.literal('all'), z.array(reference).min(1).max(1000).readonly()])
export const Template = record({
  pages: FurniturePages,
  header: label,
  footer: label,
  number: record({ start: z.pipe(number.shape.start, Amount), padding: z.pipe(number.shape.padding, Amount) }),
})
export type Template = z.output<typeof Template>
export const FurnitureUpdate = record({ before: Template.nullable(), after: Template.nullable() })
export type FurnitureUpdate = z.output<typeof FurnitureUpdate>
export interface FurnitureState {
  readonly furniture?: {
    readonly template: Template | null
    readonly watermarks: Stamps
    readonly bates: Labels | undefined
    readonly check: (update: FurnitureUpdate | StampUpdate | BatesUpdate) => Refusal | undefined
    readonly apply: (update: FurnitureUpdate | StampUpdate | BatesUpdate) => void
  }
}
export function validateTemplate(input: z.output<typeof Furniture>, available: readonly string[]) {
  if ([input.header, input.footer].some((value) => /[{}]/.test(value.replaceAll(/\{pages?\}/g, ''))))
    return refuse('invalid', 'Use {page} and {pages} as running text fields')
  if (input.pages === 'all') return undefined
  const chosen = new Set(input.pages)
  if (chosen.size !== input.pages.length) return refuse('invalid', 'Choose each page only once')
  const current = new Set(available)
  if (input.pages.some((id) => !current.has(id)))
    return refuse('deleted', 'A page in the running text selection no longer exists')
  return undefined
}
export function runningText(
  template: Pick<z.output<typeof Furniture>, 'header' | 'footer' | 'number'>,
  index: number,
  total: number,
) {
  const substitute = (text: string) =>
    text
      .replaceAll('{page}', String(template.number.start + index).padStart(template.number.padding, '0'))
      .replaceAll('{pages}', String(total))
  return { header: substitute(template.header), footer: substitute(template.footer) }
}
export type Running = {
  readonly template: Pick<z.output<typeof Furniture>, 'header' | 'footer' | 'number'> & { readonly all: boolean }
  readonly header: string
  readonly footer: string
}
export const letterWidth = 5.4
export function labels(page: PageSpace & { readonly running?: Running; readonly bates?: string }) {
  const { width, height } = dimensions(page)
  const output: { readonly text: string; readonly x: number; readonly y: number }[] = []
  const pair = page.running
  if (pair !== undefined) {
    for (const { text, y } of [
      { text: pair.header, y: 12 },
      { text: pair.footer, y: height - 6 },
    ])
      if (text !== '') output.push({ text, y, x: (width - text.length * letterWidth) / 2 })
  }
  if (page.bates !== undefined)
    output.push({ text: page.bates, x: width - page.bates.length * letterWidth - 6, y: height - 18 })
  return output
}
