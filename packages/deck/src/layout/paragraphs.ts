import { mayOpen, plainParagraph, type Bullet, type FontKey, type LineSpacing, type Paragraph, type TabStop, type TextRun } from '@office/draw'
import { child, childrenOf, numberAt, type Element } from '@office/ooxml'
import { inkIn, inkOf, isColour, type Ink, type Palette } from '../model/colour.ts'
import { fillIn, readFill } from '../model/read-fill.ts'
import { readReference } from '../model/relations.ts'
import { runsOf, type Run } from '../model/text-body.ts'
import { paragraphSettings, runSettingsOver } from '../model/text-layers.ts'
import { numberText, Numbering } from './numbering.ts'

export interface ThemeFonts { readonly heading: string; readonly body: string }
export interface TextAround {
  readonly palette: Palette
  readonly fonts: ThemeFonts
  readonly slideNumber: number
  readonly numberOf: (path: string) => number | undefined
  readonly note: (text: string) => void
  readonly of: string
}
const isOn = (e: Element, name: string): boolean => e.attributes[name] === '1' || e.attributes[name] === 'true'
const points = (e: Element | undefined, name: string): number | undefined => { const n = numberAt(e, name); return n === undefined ? undefined : n / 12_700 }
const black: Ink = { colour: '#000000', opacity: 1 } as const

function family(settings: Element, { fonts }: TextAround): string {
  const name = child(settings, 'a:latin')?.attributes['typeface'] ?? '+mn-lt'
  return name === '' || name.startsWith('+mn') ? fonts.body : name.startsWith('+mj') ? fonts.heading : name
}
const fontOf = (settings: Element, around: TextAround): FontKey => ({ family: family(settings, around), bold: isOn(settings, 'b'), italic: isOn(settings, 'i') })
const sizeOf = (settings: Element): number => (numberAt(settings, 'sz') ?? 1800) / 100

function colourOf(settings: Element, around: TextAround): Ink {
  const e = fillIn(settings), fill = e === undefined ? undefined : readFill(e, around.palette)
  if (fill?.kind === 'solid') return fill.ink
  if (fill?.kind === 'none') return { colour: '#000000', opacity: 0 }
  if (fill?.kind === 'gradient') { around.note('Text with a gradient is drawn in one colour'); return fill.stops[0] ?? black }
  if (fill?.kind === 'pattern') { around.note('Text with a pattern is drawn in one colour'); return fill.fore }
  if (fill?.kind === 'picture') around.note('Text filled with a picture is drawn in one colour')
  return { colour: around.palette.colours.get('tx1') ?? '#000000', opacity: 1 }
}
const underlines: ReadonlyMap<string, NonNullable<TextRun['underline']>> = new Map([['dbl', 'double'], ['heavy', 'heavy'], ['dotted', 'dotted'], ['dottedHeavy', 'dotted'], ['dash', 'dashed'], ['dashHeavy', 'dashed'], ['dashLong', 'dashed'], ['dashLongHeavy', 'dashed'], ['dotDash', 'dashed'], ['dotDashHeavy', 'dashed'], ['dotDotDash', 'dashed'], ['dotDotDashHeavy', 'dashed'], ['wavy', 'wavy'], ['wavyHeavy', 'wavy'], ['wavyDbl', 'wavy']])
const underlineOf = (name: string | undefined): TextRun['underline'] => (name === undefined || name === 'none' ? undefined : underlines.get(name) ?? 'single')

function linkIn(settings: Element, around: TextAround): string | undefined {
  const reference = readReference(child(settings, 'a:hlinkClick')?.attributes['r:id'])
  if (reference === undefined) return undefined
  if (reference.external) return mayOpen(reference.target) ? reference.target : undefined
  const number = around.numberOf(reference.target)
  return number === undefined ? undefined : `#${number}`
}
const keepsColour = (settings: Element): boolean => childrenOf(child(child(settings, 'a:hlinkClick'), 'a:extLst'), 'a:ext').some((x) => child(x, 'ahyp:hlinkClr')?.attributes['val'] === 'tx')

export function textRun(text: string, settings: Element, around: TextAround): TextRun {
  const linked = child(settings, 'a:hlinkClick'), link = linkIn(settings, around), ink = linked !== undefined && !keepsColour(settings) ? { colour: around.palette.colours.get('hlink') ?? '#0563C1', opacity: 1 } : colourOf(settings, around), size = sizeOf(settings)
  const highlight = inkIn(child(settings, 'a:highlight'), around.palette), raise = (numberAt(settings, 'baseline') ?? 0) / 100_000, spacing = (numberAt(settings, 'spc') ?? 0) / 100, kern = numberAt(settings, 'kern') ?? 0, { cap, strike } = settings.attributes
  if (hasOutline(child(settings, 'a:ln'))) around.note('Text with an outline is drawn without it')
  if ((child(settings, 'a:effectLst')?.children.length ?? 0) > 0) around.note('Text with a shadow or a glow is drawn without it')
  return {
    text, font: fontOf(settings, around), size, colour: ink.colour, ...(ink.opacity === 1 ? {} : { opacity: ink.opacity }), of: around.of,
    ...(linked !== undefined ? { underline: 'single' as const } : underlineOf(settings.attributes['u']) === undefined ? {} : { underline: underlineOf(settings.attributes['u']) }),
    ...(strike === 'sngStrike' ? { strike: 'single' as const } : strike === 'dblStrike' ? { strike: 'double' as const } : {}), ...(raise === 0 ? {} : { raise }), ...(spacing === 0 ? {} : { spacing }),
    ...(cap === 'all' || cap === 'small' ? { caps: cap } : {}), ...(highlight === undefined ? {} : { highlight: highlight.colour }), ...(link === undefined ? {} : { link }), ...(kern > 0 && size * 100 >= kern ? { kerning: true } : {}),
  }
}
const hasOutline = (line: Element | undefined): boolean => { const fill = fillIn(line); return fill !== undefined && fill.name !== 'a:noFill' }

function shownText(run: Run, around: TextAround): string {
  if (run.kind === 'break') return '\v'
  const type = run.kind === 'field' ? run.element.attributes['type'] ?? '' : ''
  if (type === 'slidenum') return String(around.slideNumber)
  if (type.startsWith('datetime')) around.note('A date that follows the day is shown as it was when the file was saved')
  return run.text
}
const spacingOf = (holder: Element | undefined): LineSpacing | undefined => {
  const percent = numberAt(child(holder, 'a:spcPct'), 'val'), exact = numberAt(child(holder, 'a:spcPts'), 'val')
  return percent !== undefined ? { kind: 'percent', value: percent / 1000 } : exact !== undefined ? { kind: 'exactly', value: exact / 100 } : undefined
}
const aligns: ReadonlyMap<string, Paragraph['align']> = new Map([['ctr', 'center'], ['r', 'right'], ['just', 'justify'], ['justLow', 'justify'], ['dist', 'distributed'], ['thaiDist', 'distributed']])
const turnedRound: ReadonlyMap<string, Paragraph['align']> = new Map([['left', 'right'], ['right', 'left']])
function alignOf(settings: Element): Paragraph['align'] { const onPaper = aligns.get(settings.attributes['algn'] ?? 'l') ?? 'left'; return isOn(settings, 'rtl') ? turnedRound.get(onPaper) ?? onPaper : onPaper }
const tabAligns: ReadonlyMap<string, TabStop['align']> = new Map([['ctr', 'center'], ['r', 'right'], ['dec', 'decimal']])

function bulletOf(settings: Element, first: TextRun, number: { readonly scheme: string; readonly number: number } | undefined, around: TextAround): Bullet | undefined {
  const sign = child(settings, 'a:buChar')?.attributes['char'], numbered = number === undefined ? undefined : numberText(number.scheme, number.number), pictured = child(settings, 'a:buBlip') !== undefined
  const text = numbered?.text ?? sign ?? (pictured ? '•' : undefined)
  if (text === undefined || text === '') return undefined
  if (pictured) around.note('A bullet that is a picture is drawn as a dot')
  if (numbered?.exact === false) around.note('Numbers in a local numbering style are drawn as 1, 2, 3')
  const face = child(settings, 'a:buFont')?.attributes['typeface'], own = child(settings, 'a:buClr'), percent = numberAt(child(settings, 'a:buSzPct'), 'val'), exact = numberAt(child(settings, 'a:buSzPts'), 'val')
  const name = face === undefined ? first.font.family : face.startsWith('+mj') ? around.fonts.heading : face.startsWith('+mn') || face === '' ? around.fonts.body : face, colour = own === undefined ? undefined : own.children.flatMap((c) => (typeof c !== 'string' && isColour(c) ? [inkOf(c, around.palette).colour] : []))[0]
  return { text, font: { family: name, bold: numbered !== undefined && first.font.bold, italic: numbered !== undefined && first.font.italic }, size: exact !== undefined ? exact / 100 : first.size * (percent ?? 100_000) / 100_000, colour: colour ?? first.colour }
}

export function paragraphsFor(body: Element, layers: readonly Element[], around: TextAround): readonly Paragraph[] {
  const numbering = new Numbering()
  return childrenOf(body, 'a:p').map((p) => {
    const own = child(p, 'a:pPr'), settings = paragraphSettings(layers, own), level = numberAt(own, 'lvl') ?? 0, runs = runsOf(p).map((run) => textRun(shownText(run, around), runSettingsOver(settings, child(run.element, 'a:rPr')), around))
    if (p.children.some((c) => typeof c !== 'string' && (c.name === 'a14:m' || c.name === 'mc:AlternateContent'))) around.note('A formula in a text is not drawn')
    const ended = runSettingsOver(settings, child(p, 'a:endParaRPr')), last = textRun('', ended, around), empty = runs.every((r) => r.text === ''), first = runs.find((r) => r.text !== '') ?? last, number = numbering.next(level, settings, empty)
    const bullet = empty || child(settings, 'a:buNone') !== undefined ? undefined : bulletOf(settings, first, number, around), left = points(settings, 'marL') ?? 0, indent = points(settings, 'indent') ?? 0
    const line = spacingOf(child(settings, 'a:lnSpc')) ?? { kind: 'percent', value: 100 }, gap = (name: string): number => { const s = spacingOf(child(settings, name)); return s === undefined ? 0 : s.kind === 'percent' ? s.value / 100 * first.size * 1.2 : s.value }
    return plainParagraph(runs, {
      empty: { font: last.font, size: last.size }, align: alignOf(settings), left, right: points(settings, 'marR') ?? 0, first: Math.max(indent, -left), line, before: gap('a:spcBef'), after: gap('a:spcAft'),
      tabs: childrenOf(child(settings, 'a:tabLst'), 'a:tab').map((t): TabStop => ({ at: points(t, 'pos') ?? 0, align: tabAligns.get(t.attributes['algn'] ?? '') ?? 'left' })), tabEvery: points(settings, 'defTabSz') ?? 72, rightToLeft: isOn(settings, 'rtl'), ...(bullet === undefined ? {} : { bullet }),
    })
  })
}
