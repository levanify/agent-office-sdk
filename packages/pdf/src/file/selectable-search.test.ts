import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, pageAsSvg } from '@office/draw'
import { it, expect } from 'vitest'
import * as office from '../public.ts'
import { pageBytes } from './physical-page.cases.ts'
import { importSample } from './imported-text.cases.ts'

function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw Error(result.message)
  return result
}

it('L09 builds a typed PDF search request for an inclusive page range and exact case [cap:PD-04]', () => {
  const api: {
    readonly pdfSearch: (input: {
      readonly query: string
      readonly pageRange?: { readonly first: number; readonly last: number }
      readonly options?: { readonly caseSensitive: boolean }
    }) => { readonly what: 'object'; readonly place: string } | Refusal
  } = office
  expect(api).toHaveProperty('pdfSearch')
  expect(api.pdfSearch({ query: 'AB', pageRange: { first: 1, last: 2 }, options: { caseSensitive: true } })).toEqual({
    what: 'object',
    place: 'pdf.search {"query":"AB","pageRange":{"first":1,"last":2},"options":{"caseSensitive":true}}',
  })
  expect(api.pdfSearch({ query: 'AB', pageRange: { first: 2, last: 1 } })).toHaveProperty('refused', 'invalid')
  expect(api.pdfSearch({ query: 'A'.repeat(257) })).toHaveProperty('refused', 'invalid')
})
it('L09 excludes invisible and partially clipped PDF glyphs without joining text across them [cap:PD-04]', () => {
  const bytes = Buffer.from(pageBytes(2, true, false, false)).toString('latin1')
  const at = (x: string) => done(office.openPdf(Buffer.from(bytes.replace('30 40 Td', x + ' 40 Td'), 'latin1')))
  expect(at('00').search({ query: 'A' })).toEqual([])
  expect(at('06').search({ query: 'AB' })).toEqual([])
  expect(done(at('06').search({ query: 'B' }))[0]?.text).toBe('B')
  expect(at('99').search({ query: 'AB' })).toHaveLength(1)
})
it('L09 refuses to search a PDF text stream with unsupported optional visibility [cap:PD-04]', () => {
  const reader = done(office.openPdf(importSample('layered')))
  expect(reader.search({ query: 'BEFORE' })).toHaveProperty('refused', 'unsupported')
})
it('L09 paints adjacent imported PDF glyphs at the same physical positions as search hits [cap:PD-04]', async () => {
  const fonts = await loadFonts(
    (name) => readFile(new URL('../../../draw/fonts/' + name, import.meta.url)),
    ['Liberation Mono'],
  )
  const face = fonts.face({ family: 'Liberation Mono', bold: false, italic: false })
  const reader = done(office.openPdf(pageBytes(2, true, false, false), face))
  const preview = reader.render({ page: 1 })
  expect(preview).toMatchObject({ id: '3 0 R', drawing: { width: 100, height: 200 } })
  const { drawing } = done(preview)
  expect(drawing.notExact.join(' ')).toContain('Liberation Mono')
  expect(pageAsSvg(drawing, fonts, () => undefined)).toContain('<path')
  expect(done(reader.thumbnail({ page: 1, size: 100 })).drawing.width).toBe(50)
  expect(done(reader.search({ query: 'ab' }))[0]?.quads).toEqual([
    [56, 40, 56, 52, 36, 52, 36, 40],
    [56, 52, 56, 62, 36, 62, 36, 52],
  ])
})
