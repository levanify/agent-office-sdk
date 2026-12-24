import { refuse, type Refusal } from '@office/core'
import { z } from 'zod'
import { quad, type Glyph } from '../model/glyph.ts'
import { transform } from '../model/page-space.ts'
import type { Match, Search } from '../read/search.ts'
import type { Pdfium } from './engine.ts'
import type { PdfPage } from './pages.ts'

export interface PageText {
  readonly text: string
  readonly glyphs: readonly (Glyph | undefined)[]
}

const mostMatches = 10000
const pageNumber = z.int().positive().optional()
const Query = z.strictObject({
  query: z.string().min(1).max(256),
  first: pageNumber,
  last: pageNumber,
  caseSensitive: z.boolean().optional(),
})

export function readText(pdfium: Pdfium, handle: number, index: number): PageText {
  const { calls } = pdfium
  const page = calls.FPDF_LoadPage(handle, index)
  if (page === 0) return { text: '', glyphs: [] }
  const letters = calls.FPDFText_LoadPage(page)
  const glyphs: (Glyph | undefined)[] = []
  let text = ''
  for (let i = 0; i < calls.FPDFText_CountChars(letters); i++) {
    const code = calls.FPDFText_GetUnicode(letters, i)
    if (code === 0) continue
    const letter = String.fromCodePoint(code)
    if (/\s/u.test(letter)) {
      if (text.endsWith(' ') || text === '') continue
      text += ' '
      glyphs.push(undefined)
      continue
    }
    const found = pdfium.floats(4, (at) => calls.FPDFText_GetLooseCharBox(letters, i, at))
    const [left = 0, top = 0, right = 0, bottom = 0] = found ?? []
    text += letter
    for (const _ of letter.split('')) glyphs.push(found === undefined ? undefined : { left, top, right, bottom })
  }
  calls.FPDFText_ClosePage(letters)
  calls.FPDF_ClosePage(page)
  return { text, glyphs }
}

function joined(glyphs: readonly (Glyph | undefined)[]): readonly Glyph[] {
  const rows: Glyph[] = []
  for (const glyph of glyphs) {
    if (glyph === undefined) continue
    const row = rows.at(-1)
    const height = glyph.top - glyph.bottom
    if (row !== undefined && Math.abs(row.bottom - glyph.bottom) < height / 4 && glyph.left >= row.left)
      rows[rows.length - 1] = {
        left: row.left,
        right: Math.max(row.right, glyph.right),
        bottom: Math.min(row.bottom, glyph.bottom),
        top: Math.max(row.top, glyph.top),
      }
    else rows.push(glyph)
  }
  return rows
}

export function findText(
  pages: readonly PdfPage[],
  textOf: (index: number) => PageText,
  request: Search,
): readonly Match[] | Refusal {
  const parsed = Query.safeParse(request)
  if (!parsed.success) return refuse('invalid', 'Choose a query of 1 to 256 characters and a valid page range')
  const { first = 1, last = pages.length, query, caseSensitive } = parsed.data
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
    const matrix = transform(page, 1, 0, 0)
    for (const { 0: found, index: at } of text.matchAll(pattern)) {
      if (matches.length >= mostMatches) return refuse('unsupported', 'Narrow the query or page range')
      const quads = joined(glyphs.slice(at, at + found.length)).map((glyph) => quad(matrix, glyph))
      if (quads.length > 0) matches.push({ page: index + 1, id: page.id, text: found, quads })
    }
  }
  return matches
}
