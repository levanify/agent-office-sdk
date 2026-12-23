import { readFile } from 'node:fs/promises'
import { loadFonts, type FontKey } from '@office/draw'
const fontFolder = new URL('../../../draw/fonts/', import.meta.url)

const families = [
  'Liberation Sans',
  'Liberation Serif',
  'Liberation Mono',
  'Liberation Sans condensed',
  'Carlito',
  'Caladea',
  'DejaVu Sans',
]
export const fitFonts = (): readonly FontKey[] =>
  families.flatMap((family) => [0, 1, 2, 3].map((index) => ({ family, bold: index % 2 === 1, italic: index >= 2 })))
const characters = (from: number, to: number) =>
  Array.from({ length: to - from + 1 }, (_, i) => String.fromCharCode(from + i)).join('')
const alphabet = characters(32, 126) + characters(160, 255) + '€£¥₹₩₽₺₫₴₪₦₱−–—“”‘’…‰‱°†‡• '

export async function fitMetrics(): Promise<string> {
  const fonts = await loadFonts((file) => readFile(new URL(file, fontFolder)))
  const letters = [...new Set(alphabet)].join('')
  const rows = fitFonts().map((key) => {
    const {
      metrics: { ascent, descent },
      unitsPerEm,
    } = fonts.face(key)
    const widths = Array.from(letters, (letter) => Math.round(fonts.width(letter, key) * unitsPerEm))
    return JSON.stringify([
      key.family + (key.bold ? '|b' : '|') + (key.italic ? 'i' : ''),
      { unitsPerEm, ascent, descent, widths },
    ])
  })
  return [
    'interface Face { readonly unitsPerEm: number; readonly ascent: number; readonly descent: number; readonly widths: readonly number[] }',
    'export const letters = ' + JSON.stringify(letters),
    'export const faces: ReadonlyMap<string, Face> = new Map([',
    ...rows.map((row) => row + ','),
    '])',
  ].join('\n')
}
