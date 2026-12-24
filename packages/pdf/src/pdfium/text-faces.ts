import type { Face } from '../model/page-content.ts'
import type { Pdfium } from './engine.ts'

const trueType = 2
const measured = 1000

export interface Faces {
  readonly of: (face: Face) => number
  readonly close: () => void
}

export function fileOf({ family, bold, italic }: Face): string {
  const style = (bold ? 'Bold' : '') + (italic ? 'Italic' : '')
  return family.replace(' ', '') + '-' + (style === '' ? 'Regular' : style) + '.ttf'
}

export function facesOf(pdfium: Pdfium, doc: number): Faces {
  const loaded = new Map<string, number>()
  return {
    of: (face) => {
      const file = fileOf(face)
      const known = loaded.get(file)
      if (known !== undefined) return known
      const bytes = pdfium.fonts.get(file)
      const font =
        bytes === undefined
          ? 0
          : pdfium.withBytes(bytes, (at) => pdfium.calls.FPDFText_LoadFont(doc, at, bytes.length, trueType, true))
      loaded.set(file, font)
      return font
    },
    close: () => {
      for (const font of loaded.values()) if (font !== 0) pdfium.calls.FPDFFont_Close(font)
    },
  }
}

export function widthOf(pdfium: Pdfium, font: number, letter: string): number {
  const code = letter.codePointAt(0) ?? 0
  return (pdfium.floats(1, (at) => pdfium.calls.FPDFFont_GetGlyphWidth(font, code, measured, at))?.[0] ?? 0) / measured
}

export const lettersOf = (text: string): readonly string[] =>
  Array.from(new Set(Array.from(text.replaceAll(/\s/gu, ''))))

export function draws(pdfium: Pdfium, font: number, letters: readonly string[]): boolean {
  const { calls } = pdfium
  return letters.every((letter) => {
    const path = calls.FPDFFont_GetGlyphPath(font, letter.codePointAt(0) ?? 0, measured)
    return path !== 0 && calls.FPDFGlyphPath_CountGlyphSegments(path) > 0 && widthOf(pdfium, font, letter) > 0
  })
}

export function wrapped(
  text: string,
  width: number,
  measure: (letter: string) => number,
  indent = 0,
): readonly string[] {
  const rows: string[] = []
  for (const paragraph of text.split('\n')) {
    let row = ''
    let used = rows.length === 0 ? indent : 0
    for (const word of paragraph.split(/(?<=\s)/u)) {
      const letters = Array.from(word)
      const wide = letters.reduce((sum, letter) => sum + measure(letter), 0)
      const visible = Array.from(word.trimEnd()).reduce((sum, letter) => sum + measure(letter), 0)
      if (row !== '' && used + visible > width) {
        rows.push(row.trimEnd())
        row = ''
        used = 0
      }
      if (visible <= width) {
        row += word
        used += wide
        continue
      }
      for (const letter of letters) {
        const step = measure(letter)
        if (row !== '' && used + step > width) {
          rows.push(row)
          row = ''
          used = 0
        }
        row += letter
        used += step
      }
    }
    rows.push(row.trimEnd())
  }
  return rows
}
