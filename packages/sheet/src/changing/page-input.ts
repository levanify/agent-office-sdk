import { Schema, Struct } from 'effect'
import { taking } from '@office/core'
import type { Page } from '../model/sheet-parts.ts'
import { RangeAddress } from './inputs.ts'

export const papers = { Letter: 1, Tabloid: 3, Legal: 5, A3: 8, A4: 9, A5: 11 } as const
const Third = Schema.optional(Schema.String.check(Schema.isMaxLength(200)))
export const Heading = Schema.NullOr(
  Schema.Union([Schema.String.check(Schema.isMaxLength(250)), taking({ left: Third, centre: Third, right: Third })]),
).annotate({
  description:
    'Text, in the middle unless you say where. {page}, {pages}, {date}, {time}, {file} and {sheet} are filled in when it prints',
})
const codes: Readonly<Record<string, string>> = {
  page: '&P',
  pages: '&N',
  date: '&D',
  time: '&T',
  file: '&F',
  sheet: '&A',
}
const coded = (text: string): string =>
  text.replaceAll('&', '&&').replace(/\{(\w+)\}/g, (all, name: string) => codes[name] ?? all)
export function headingCode(said: NonNullable<typeof Heading.Type>): string {
  const { left, centre, right } = typeof said === 'string' ? { left: undefined, centre: said, right: undefined } : said
  return [
    ['&L', left],
    ['&C', centre],
    ['&R', right],
  ]
    .map(([mark, text]) =>
      text === undefined || text === '' ? '' : `${mark}${/^\d/.test(text) ? ' ' : ''}${coded(text)}`,
    )
    .join('')
}
const points = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(1_584)),
  Lines = Schema.Array(RangeAddress).check(Schema.isMaxLength(1_000))
export const PageInput = Schema.Struct(
  Struct.map(
    Schema.Struct({
      printArea: Schema.NullOr(Schema.Union([RangeAddress, Schema.Array(RangeAddress).check(Schema.isMaxLength(100))])),
      direction: Schema.Literals(['portrait', 'landscape']),
      paper: Schema.Literals(['Letter', 'Tabloid', 'Legal', 'A3', 'A4', 'A5']),
      scale: Schema.Int.check(Schema.isGreaterThanOrEqualTo(10), Schema.isLessThanOrEqualTo(400)).annotate({
        description: 'In percent',
      }),
      fitWide: Schema.Int.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(32_767)).annotate({
        description: 'Pages across. 0 means as many as it takes',
      }),
      fitTall: Schema.Int.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(32_767)).annotate({
        description: 'Pages down. 0 means as many as it takes',
      }),
      margins: taking(
        Struct.map(
          taking({ left: points, right: points, top: points, bottom: points, header: points, footer: points }).fields,
          Schema.optional,
        ),
      ).annotate({ description: 'Points' }),
      header: Heading,
      footer: Heading,
      repeatRows: Schema.NullOr(RangeAddress).annotate({
        description: 'Rows at the top of every page, such as Revenue!1:2',
      }),
      repeatColumns: Schema.NullOr(RangeAddress),
      breaksBeforeRows: Lines.annotate({
        description: 'A new page begins at each of these rows, such as Revenue!14:14',
      }),
      breaksBeforeColumns: Lines,
      centredAcross: Schema.Boolean,
      centredDown: Schema.Boolean,
      gridLines: Schema.Boolean,
      headings: Schema.Boolean,
      overThenDown: Schema.Boolean,
    }).fields,
    Schema.optional,
  ),
)
export type PageInput = typeof PageInput.Type
export type PageChange = { readonly [K in keyof Page]?: Page[K] | undefined }
