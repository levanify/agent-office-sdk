import { refuse, isRefusal } from '@office/core'
import { lettersOf } from '../file/markup-objects.ts'
import { letterRows } from '../model/letter-rows.ts'
import type { IndexedPdfReader } from './pdf-reader.ts'

export function lettersOn(
  pages: readonly Parameters<typeof lettersOf>[0][],
  file: Parameters<typeof lettersOf>[1],
): IndexedPdfReader['letters'] {
  return (page) => {
    const sheet = pages[page - 1]
    if (sheet === undefined) return refuse('invalid', 'Choose a page in this PDF')
    const lines = lettersOf(sheet, file)
    if (isRefusal(lines)) return lines
    let before = 0
    return lines.flatMap(({ text, glyphs }) => {
      const start = before
      before += glyphs.length
      return glyphs.includes(undefined)
        ? []
        : letterRows(
            text,
            glyphs.map((glyph) => glyph?.quad),
          ).map((row) => ({ ...row, start: start + row.start }))
    })
  }
}
