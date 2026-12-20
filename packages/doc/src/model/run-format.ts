import { child, type Element } from '@office/ooxml'
import { readLine, type Line } from './lines.ts'
import { colourIn, highlightColour, type Theme, type Typefaces } from './theme.ts'
import { isOn, lengthOf, switchOf, valueOf } from './tree.ts'

export interface RunFormat {
  readonly font: string
  readonly eastAsianFont: string
  readonly complexFont: string
  readonly size: number
  readonly bold: boolean
  readonly italic: boolean
  readonly underline: string | undefined
  readonly underlineColour: string | undefined
  readonly strike: boolean
  readonly doubleStrike: boolean
  readonly colour: string | undefined
  readonly highlight: string | undefined
  readonly fill: string | undefined
  readonly raised: 'superscript' | 'subscript' | undefined
  readonly position: number
  readonly spacing: number
  readonly stretch: number
  readonly kerning: number | undefined
  readonly caps: boolean
  readonly smallCaps: boolean
  readonly hidden: boolean
  readonly rightToLeft: boolean
  readonly language: string | undefined
  readonly box: Line | undefined
}
export const textBackground = (look: RunFormat): string | undefined => look.highlight ?? look.fill
export const scriptOf = (look: RunFormat): 'super' | 'sub' | undefined => look.raised === undefined ? undefined : look.raised === 'superscript' ? 'super' : 'sub'
export type PartialRun = { readonly [Name in keyof RunFormat]?: RunFormat[Name] }
type Filling = { -readonly [Name in keyof PartialRun]: PartialRun[Name] }

export const plainRun: Readonly<RunFormat> = {
  font: 'Times New Roman', eastAsianFont: 'Times New Roman', complexFont: 'Times New Roman', size: 10, bold: false, italic: false, underline: undefined, underlineColour: undefined, strike: false, doubleStrike: false, colour: undefined, highlight: undefined, fill: undefined,
  raised: undefined, position: 0, spacing: 0, stretch: 1, kerning: undefined, caps: false, smallCaps: false, hidden: false, rightToLeft: false, language: undefined, box: undefined,
}
const toggles = [['bold', 'w:b'], ['italic', 'w:i'], ['caps', 'w:caps'], ['smallCaps', 'w:smallCaps'], ['strike', 'w:strike'], ['doubleStrike', 'w:dstrike'], ['hidden', 'w:vanish']] as const

function themed(theme: Theme, name: string | undefined, slot: keyof Typefaces): string | undefined {
  if (name === undefined) return undefined
  const found = (name.startsWith('major') ? theme.major : theme.minor)[slot]
  return found === '' ? undefined : found
}
function putFonts(theme: Theme, fonts: Element, out: Filling): void {
  const a = fonts.attributes
  const latin = themed(theme, a['w:asciiTheme'] ?? a['w:hAnsiTheme'], 'latin') ?? a['w:ascii'] ?? a['w:hAnsi'], eastAsian = themed(theme, a['w:eastAsiaTheme'], 'eastAsian') ?? a['w:eastAsia'], complex = themed(theme, a['w:cstheme'], 'complex') ?? a['w:cs']
  if (latin !== undefined) out.font = latin
  if (eastAsian !== undefined) out.eastAsianFont = eastAsian
  if (complex !== undefined) out.complexFont = complex
}
export function readRun(theme: Theme, p: Element | undefined): PartialRun {
  if (p === undefined) return {}
  const out: Filling = {}, fonts = child(p, 'w:rFonts')
  if (fonts !== undefined) putFonts(theme, fonts, out)
  const size = lengthOf(valueOf(p, 'w:sz'), 2), position = lengthOf(valueOf(p, 'w:position'), 2), spacing = lengthOf(valueOf(p, 'w:spacing')), stretch = Number.parseFloat(valueOf(p, 'w:w') ?? ''), kerning = lengthOf(valueOf(p, 'w:kern'), 2)
  if (size !== undefined && size > 0) out.size = size
  if (position !== undefined) out.position = position
  if (spacing !== undefined) out.spacing = spacing
  if (stretch > 0) out.stretch = stretch / 100
  if (kerning !== undefined) out.kerning = kerning
  for (const [name, tag] of toggles) { const on = switchOf(p, tag); if (on !== undefined) out[name] = on }
  const rightToLeft = switchOf(p, 'w:rtl')
  if (rightToLeft !== undefined) out.rightToLeft = rightToLeft
  const under = child(p, 'w:u'), colour = child(p, 'w:color'), highlight = valueOf(p, 'w:highlight'), shade = child(p, 'w:shd'), raised = valueOf(p, 'w:vertAlign'), box = child(p, 'w:bdr'), language = child(p, 'w:lang')?.attributes['w:val']
  if (under !== undefined) {
    const kind = under.attributes['w:val'] ?? 'none'
    out.underline = isOn(kind) ? kind : undefined
    out.underlineColour = colourIn(theme, under, 'border')
  }
  if (colour !== undefined) out.colour = colourIn(theme, colour)
  if (highlight !== undefined) out.highlight = highlightColour(highlight)
  if (shade !== undefined) out.fill = colourIn(theme, shade, 'fill')
  if (raised !== undefined) out.raised = raised === 'superscript' || raised === 'subscript' ? raised : undefined
  if (box !== undefined) out.box = readLine(theme, box)
  if (language !== undefined) out.language = language
  return out
}

export function withStyleToggles(under: PartialRun, over: PartialRun): PartialRun {
  const out: Filling = { ...under, ...over }
  for (const [name] of toggles) if (over[name] === true && under[name] === true) out[name] = false
  return out
}
export const finishedRun = (format: PartialRun): RunFormat => ({ ...plainRun, ...format })
