import { plainParagraph, type Paragraph, type TextRun } from '@office/draw'

export interface HeaderFacts { readonly page: number; readonly pages: number; readonly sheet: string; readonly file: string; readonly date: string; readonly time: string }
export interface HeaderParts { readonly left: readonly Paragraph[]; readonly center: readonly Paragraph[]; readonly right: readonly Paragraph[]; readonly picture: boolean }
type Place = 'left' | 'center' | 'right'
type Style = Omit<TextRun, 'text'>
interface Said { readonly place: Place; readonly run: TextRun }

export function headerParts(text: string, usual: { readonly family: string; readonly size: number }, facts: HeaderFacts, scale: number): HeaderParts {
  const codes = /&(?:"([^"]*)"|K([0-9A-Fa-f]{6}|\d\d[+-]\d{3})|(\d{1,3})|([A-Za-z&]))|([^&]+)|&/g, fresh = (): Style => ({ font: { family: usual.family, bold: false, italic: false }, size: usual.size * scale, colour: '#000000' }), said: Said[] = []
  let place: Place = 'center', style = fresh(), picture = false
  const say = (words: string): void => { said.push({ place, run: { ...style, text: words } }) }, go = (to: Place): void => { place = to; style = fresh() }
  for (const [, font, colour, size, letter, words] of text.matchAll(codes)) {
    if (words !== undefined) say(words)
    else if (font !== undefined) { const [family = '-', look = ''] = font.split(','); style = { ...style, font: { family: family === '-' || family === '' ? style.font.family : family, bold: /bold|fett|gras/i.test(look), italic: /italic|oblique|kursiv/i.test(look) } } }
    else if (colour !== undefined) style = { ...style, colour: colour.length === 6 && /^[0-9A-Fa-f]{6}$/.test(colour) ? `#${colour.toUpperCase()}` : style.colour }
    else if (size !== undefined) style = { ...style, size: Number(size) * scale }
    else switch (letter) {
      case 'L': case 'l': go('left'); break
      case 'C': case 'c': go('center'); break
      case 'R': case 'r': go('right'); break
      case 'P': case 'p': say(String(facts.page)); break
      case 'N': case 'n': say(String(facts.pages)); break
      case 'D': case 'd': say(facts.date); break
      case 'T': case 't': say(facts.time); break
      case 'A': case 'a': say(facts.sheet); break
      case 'F': case 'f': say(facts.file); break
      case '&': say('&'); break
      case 'B': case 'b': style = { ...style, font: { ...style.font, bold: !style.font.bold } }; break
      case 'I': case 'i': style = { ...style, font: { ...style.font, italic: !style.font.italic } }; break
      case 'U': case 'u': style = { ...style, underline: style.underline === undefined ? 'single' : undefined }; break
      case 'E': case 'e': style = { ...style, underline: style.underline === undefined ? 'double' : undefined }; break
      case 'S': case 's': style = { ...style, strike: style.strike === undefined ? 'single' : undefined }; break
      case 'X': case 'x': style = { ...style, raise: style.raise === undefined ? 0.33 : undefined }; break
      case 'Y': case 'y': style = { ...style, raise: style.raise === undefined ? -0.14 : undefined }; break
      case 'G': case 'g': picture = true; break
      case undefined: default: break
    }
  }
  const at = (wanted: Place): readonly Paragraph[] => linesOf(said.filter((s) => s.place === wanted).map((s) => s.run)).map((runs) => plainParagraph(runs, { align: wanted, empty: { font: fresh().font, size: fresh().size } }))
  return { left: at('left'), center: at('center'), right: at('right'), picture }
}
function linesOf(runs: readonly TextRun[]): readonly (readonly TextRun[])[] {
  const lines: TextRun[][] = [[]]
  for (const run of runs) run.text.split(/\r\n?|\n/).forEach((text, i) => { if (i > 0) lines.push([]); if (text !== '') lines.at(-1)?.push({ ...run, text }) })
  return runs.length === 0 ? [] : lines
}
