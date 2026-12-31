import type { BatesUpdate, Labels } from './bates.ts'
import type { Stamps, StampUpdate } from './watermark.ts'
import { taking, Amount, lastingText, record, refuse, type Refusal } from '@office/core'
import { Schema } from 'effect'
import { dimensions, type PageSpace } from './page-space.ts'
const id = Schema.String.check(Schema.isPattern(/^[1-9][0-9]{0,4} 0 R$/))
const ids = Schema.Array(id).check(Schema.isMinLength(1), Schema.isMaxLength(1000))
export const PageSelection = Schema.Union([Schema.Literal('all'), ids])
const text = Schema.String.check(Schema.isMaxLength(120), Schema.isPattern(/^[ -~]*$/))
const number = taking({
  start: Schema.Int.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(999990000)),
  padding: Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(9)),
})
const command = taking({ pages: PageSelection, header: text, footer: text, number })
export const Furniture = command
export const FurnitureCommand = taking({ ...command.fields, edit: Schema.Literal('pageFurniture') })
export const PageFurniture = taking({ ...command.fields, revision: Schema.Natural })
export type PageFurniture = typeof PageFurniture.Encoded
const reference = lastingText('PageReference', 10, /^[1-9][0-9]{0,4} 0 R$/)
const label = lastingText('RunningLabel', 120, /^[ -~]*$/)
export const FurniturePages = Schema.Union([
  Schema.Literal('all'),
  Schema.Array(reference).check(Schema.isMinLength(1), Schema.isMaxLength(1000)),
])
export const Template = record({
  pages: FurniturePages,
  header: label,
  footer: label,
  number: record({
    start: number.fields.start.pipe(Schema.decodeTo(Amount)),
    padding: number.fields.padding.pipe(Schema.decodeTo(Amount)),
  }),
})
export type Template = typeof Template.Type
export const FurnitureUpdate = record({ before: Schema.NullOr(Template), after: Schema.NullOr(Template) })
export type FurnitureUpdate = typeof FurnitureUpdate.Type
export interface FurnitureState {
  readonly furniture?: {
    readonly template: Template | null
    readonly watermarks: Stamps
    readonly bates: Labels | undefined
    readonly check: (update: FurnitureUpdate | StampUpdate | BatesUpdate) => Refusal | undefined
    readonly apply: (update: FurnitureUpdate | StampUpdate | BatesUpdate) => void
  }
}
export function validateTemplate(input: typeof Furniture.Type, available: readonly string[]) {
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
  template: Pick<typeof Furniture.Type, 'header' | 'footer' | 'number'>,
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
  readonly template: Pick<typeof Furniture.Type, 'header' | 'footer' | 'number'> & { readonly all: boolean }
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
