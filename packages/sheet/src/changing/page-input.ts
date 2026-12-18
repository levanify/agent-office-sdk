import { z } from 'zod'
import type { Page } from '../model/sheet-parts.ts'
import { RangeAddress } from './inputs.ts'

export const papers = { Letter: 1, Tabloid: 3, Legal: 5, A3: 8, A4: 9, A5: 11 } as const
const Third = z.string().max(200).optional()
export const Heading = z.union([z.string().max(250), z.strictObject({ left: Third, centre: Third, right: Third })]).nullable().describe('Text, in the middle unless you say where. {page}, {pages}, {date}, {time}, {file} and {sheet} are filled in when it prints')
const codes: Readonly<Record<string, string>> = { page: '&P', pages: '&N', date: '&D', time: '&T', file: '&F', sheet: '&A' }
const coded = (text: string): string => text.replaceAll('&', '&&').replace(/\{(\w+)\}/g, (all, name: string) => codes[name] ?? all)
export function headingCode(said: NonNullable<z.infer<typeof Heading>>): string {
  const { left, centre, right } = typeof said === 'string' ? { left: undefined, centre: said, right: undefined } : said
  return [['&L', left], ['&C', centre], ['&R', right]].map(([mark, text]) => (text === undefined || text === '' ? '' : `${mark}${/^\d/.test(text) ? ' ' : ''}${coded(text)}`)).join('')
}
const points = z.number().min(0).max(1_584), Lines = z.array(RangeAddress).max(1_000)
export const PageInput = z.object({
  printArea: z.union([RangeAddress, z.array(RangeAddress).max(100)]).nullable(), direction: z.enum(['portrait', 'landscape']), paper: z.enum(['Letter', 'Tabloid', 'Legal', 'A3', 'A4', 'A5']), scale: z.int().min(10).max(400).describe('In percent'),
  fitWide: z.int().min(0).max(32_767).describe('Pages across. 0 means as many as it takes'), fitTall: z.int().min(0).max(32_767).describe('Pages down. 0 means as many as it takes'),
  margins: z.strictObject({ left: points, right: points, top: points, bottom: points, header: points, footer: points }).partial().describe('Points'), header: Heading, footer: Heading,
  repeatRows: RangeAddress.nullable().describe('Rows at the top of every page, such as Revenue!1:2'), repeatColumns: RangeAddress.nullable(), breaksBeforeRows: Lines.describe('A new page begins at each of these rows, such as Revenue!14:14'), breaksBeforeColumns: Lines,
  centredAcross: z.boolean(), centredDown: z.boolean(), gridLines: z.boolean(), headings: z.boolean(), overThenDown: z.boolean(),
}).partial()
export type PageInput = z.infer<typeof PageInput>
export type PageChange = { readonly [K in keyof Page]?: Page[K] | undefined }
