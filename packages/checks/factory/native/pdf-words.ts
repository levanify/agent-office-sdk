import { execFileSync } from 'node:child_process'

export interface Page {
  readonly text: string
  readonly behind: (word: string) => string | undefined
}
interface Placed {
  readonly text: string
  readonly left: number
  readonly top: number
  readonly right: number
  readonly bottom: number
}
const finer = 2,
  options = { maxBuffer: 1 << 28 }
const signs: Readonly<Record<string, string>> = { '&amp;': '&', '&lt;': '<', '&gt;': '>', '&quot;': '"', '&#39;': "'" }

function wordsOf(page: string): readonly Placed[] {
  const found = page.matchAll(/<word xMin="([\d.-]+)" yMin="([\d.-]+)" xMax="([\d.-]+)" yMax="([\d.-]+)">([^<]*)</g)
  return [...found].map(([, left, top, right, bottom, text = '']) => ({
    text: text.replace(/&(?:amp|lt|gt|quot|#39);/g, (sign) => signs[sign] ?? sign),
    left: Number(left),
    top: Number(top),
    right: Number(right),
    bottom: Number(bottom),
  }))
}
function commonColour(picture: Buffer, { left, top, right, bottom }: Placed): string | undefined {
  const [, wide = '0', high = '0'] = /^P6\s(\d+)\s(\d+)\s\d+\s/.exec(picture.toString('latin1', 0, 40)) ?? [],
    width = Number(wide),
    height = Number(high),
    start = picture.length - width * height * 3,
    seen = new Map<string, number>()
  for (let y = Math.max(0, Math.floor(top * finer)); y < Math.min(height, bottom * finer); y++)
    for (let x = Math.max(0, Math.floor(left * finer)); x < Math.min(width, right * finer); x++) {
      const at = start + (y * width + x) * 3,
        colour = picture.toString('hex', at, at + 3)
      seen.set(colour, (seen.get(colour) ?? 0) + 1)
    }
  const [most] = [...seen].sort(([, a], [, b]) => b - a)
  return most === undefined ? undefined : '#' + most[0].toUpperCase()
}
export function pagesOf(pdf: Uint8Array | undefined): readonly Page[] {
  if (pdf === undefined) return []
  const ask = (program: string, given: readonly string[]): Buffer =>
    execFileSync(program, [...given], { ...options, input: pdf, stdio: ['pipe', 'pipe', 'ignore'] })
  const texts = ask('pdftotext', ['-layout', '-', '-']).toString('utf8').split('\f').slice(0, -1),
    places = ask('pdftotext', ['-bbox', '-', '-']).toString('utf8').split('<page ').slice(1).map(wordsOf),
    pictures = new Map<number, Buffer>()
  const pictureOf = (page: number): Buffer => {
    const known = pictures.get(page)
    if (known !== undefined) return known
    const number = String(page + 1),
      made = ask('pdftoppm', ['-r', String(72 * finer), '-f', number, '-l', number, '-'])
    pictures.set(page, made)
    return made
  }
  return texts.map((text, page) => ({
    text,
    behind: (word) => {
      const place = places[page]?.find((one) => one.text === word)
      return place === undefined ? undefined : commonColour(pictureOf(page), place)
    },
  }))
}
