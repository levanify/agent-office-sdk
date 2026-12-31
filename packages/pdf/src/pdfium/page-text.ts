import { taking, readAs, refuse, type Refusal } from '@office/core'
import { Result, Schema } from 'effect'
import { quad } from '../model/glyph.ts'
import type { VisibleGlyph } from '../model/markup.ts'
import { transform } from '../model/page-space.ts'
import type { Match, Search } from '../read/search.ts'
import type { Pdfium } from './engine.ts'
import type { PdfPage } from './pages.ts'

export interface PageText {
  readonly text: string
  readonly glyphs: readonly (VisibleGlyph | undefined)[]
}

const brokenWord = 2
const mostMatches = 10000
const pageNumber = Schema.optional(Schema.Int.check(Schema.isGreaterThan(0)))
const Query = taking({
  query: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(256)),
  first: pageNumber,
  last: pageNumber,
  caseSensitive: Schema.optional(Schema.Boolean),
})

export function readText(pdfium: Pdfium, handle: number, index: number, sheet: PdfPage): PageText {
  const { calls } = pdfium
  const matrix = transform(sheet, 1, 0, 0)
  const glyphs: (VisibleGlyph | undefined)[] = []
  let text = ''
  pdfium.onPage(handle, index, (page) => {
    const letters = calls.FPDFText_LoadPage(page)
    for (let i = 0; i < calls.FPDFText_CountChars(letters); i++) {
      const code = calls.FPDFText_GetUnicode(letters, i)
      if (code === 0) continue
      const letter = code === brokenWord ? '-' : String.fromCodePoint(code)
      if (/\s/u.test(letter)) {
        if (text.endsWith(' ') || text === '') continue
        text += ' '
        glyphs.push(undefined)
        continue
      }
      const box = pdfium.floats(4, (at) => calls.FPDFText_GetLooseCharBox(letters, i, at))
      const origin = pdfium.pair((x, y) => calls.FPDFText_GetCharOrigin(letters, i, x, y))
      const [left = 0, top = 0, right = 0, bottom = 0] = box ?? []
      const edges = { left, top, right, bottom }
      const glyph =
        box === undefined || left >= right || bottom >= top
          ? undefined
          : { ...edges, baseline: origin?.[1] ?? bottom, quad: quad(matrix, edges) }
      text += letter
      glyphs.push(glyph)
      for (let extra = 1; extra < letter.length; extra++) glyphs.push(undefined)
    }
    calls.FPDFText_ClosePage(letters)
  })
  return { text, glyphs }
}

export function findText(
  pages: readonly PdfPage[],
  textOf: (index: number) => PageText,
  request: Search,
): readonly Match[] | Refusal {
  const parsed = readAs(Query, request)
  if (Result.isFailure(parsed)) return refuse('invalid', 'Choose a query of 1 to 256 characters and a valid page range')
  const { first = 1, last = pages.length, query, caseSensitive } = parsed.success
  if (last > pages.length || first > last) return refuse('invalid', 'Choose an ordered page range within the file')
  const needle = query
    .trim()
    .replaceAll(/\s+/gu, ' ')
    .replaceAll(/[.*+?^${}()|[\]\\]/g, String.raw`\$&`)
  if (needle === '') return refuse('invalid', 'Search for at least one letter')
  const pattern = new RegExp(needle, caseSensitive === true ? 'gu' : 'giu')
  const matches: Match[] = []
  for (const [index, page] of pages.entries()) {
    if (index + 1 < first || index >= last) continue
    const { text, glyphs } = textOf(index)
    for (const { 0: found, index: at } of text.matchAll(pattern)) {
      if (matches.length >= mostMatches) return refuse('unsupported', 'Narrow the query or page range')
      const quads = glyphs.slice(at, at + found.length).flatMap((glyph) => (glyph === undefined ? [] : [glyph.quad]))
      if (quads.length > 0) matches.push({ page: index + 1, id: page.id, text: found, quads })
    }
  }
  return matches
}
