import { child, childrenOf, type Element } from '@office/ooxml'
import { readBorders, type Borders } from './lines.ts'
import { colourIn, type Theme } from './theme.ts'
import { isOn, lengthOf, points, switchOf, valueOf, wholeOf } from './tree.ts'

export type Alignment = 'left' | 'center' | 'right' | 'both' | 'distribute'
export interface TabStop {
  readonly at: number
  readonly kind: 'left' | 'center' | 'right' | 'decimal' | 'bar'
  readonly leader: string | undefined
}
export interface ListPlace {
  readonly list: string
  readonly level: number
}
export interface ParagraphFormat {
  readonly align: Alignment
  readonly left: number
  readonly right: number
  readonly first: number
  readonly before: number
  readonly after: number
  readonly beforeAuto: boolean
  readonly afterAuto: boolean
  readonly line: number
  readonly lineRule: 'auto' | 'exact' | 'atLeast'
  readonly contextual: boolean
  readonly keepNext: boolean
  readonly keepLines: boolean
  readonly pageBreakBefore: boolean
  readonly widows: boolean
  readonly suppressLineNumbers: boolean
  readonly snaps: boolean
  readonly rightToLeft: boolean
  readonly noHyphens: boolean
  readonly framed: boolean
  readonly tabs: readonly TabStop[]
  readonly list: ListPlace | undefined
  readonly outline: number | undefined
  readonly borders: Borders
  readonly fill: string | undefined
}
export type TabChange = { readonly clear: number } | TabStop
export type PartialParagraph = { readonly [Name in Exclude<keyof ParagraphFormat, 'tabs'>]?: ParagraphFormat[Name] } & {
  readonly tabChanges?: readonly TabChange[]
}
type Filling = { -readonly [Name in keyof PartialParagraph]: PartialParagraph[Name] }

export const plainParagraph: Readonly<ParagraphFormat> = {
  align: 'left',
  left: 0,
  right: 0,
  first: 0,
  before: 0,
  after: 0,
  beforeAuto: false,
  afterAuto: false,
  line: 1,
  lineRule: 'auto',
  contextual: false,
  keepNext: false,
  keepLines: false,
  pageBreakBefore: false,
  widows: true,
  suppressLineNumbers: false,
  snaps: true,
  rightToLeft: false,
  noHyphens: false,
  framed: false,
  tabs: [],
  list: undefined,
  outline: undefined,
  borders: {},
  fill: undefined,
}

const alignments: ReadonlyMap<string, Alignment> = new Map<string, Alignment>([
  ['left', 'left'],
  ['start', 'left'],
  ['center', 'center'],
  ['right', 'right'],
  ['end', 'right'],
  ['both', 'both'],
  ['lowKashida', 'both'],
  ['mediumKashida', 'both'],
  ['highKashida', 'both'],
  ['thaiDistribute', 'both'],
  ['distribute', 'distribute'],
])
const tabKinds: ReadonlyMap<string, TabStop['kind']> = new Map<string, TabStop['kind']>([
  ['left', 'left'],
  ['start', 'left'],
  ['num', 'left'],
  ['center', 'center'],
  ['right', 'right'],
  ['end', 'right'],
  ['decimal', 'decimal'],
  ['bar', 'bar'],
])
const flags = [
  ['contextual', 'w:contextualSpacing'],
  ['keepNext', 'w:keepNext'],
  ['keepLines', 'w:keepLines'],
  ['pageBreakBefore', 'w:pageBreakBefore'],
  ['widows', 'w:widowControl'],
  ['suppressLineNumbers', 'w:suppressLineNumbers'],
  ['snaps', 'w:snapToGrid'],
  ['rightToLeft', 'w:bidi'],
  ['noHyphens', 'w:suppressAutoHyphens'],
] as const

export function readTabs(tabs: Element | undefined): readonly TabChange[] {
  return childrenOf(tabs, 'w:tab').flatMap((tab): readonly TabChange[] => {
    const at = points(tab, 'w:pos'),
      kind = tab.attributes['w:val'] ?? 'left',
      leader = tab.attributes['w:leader']
    if (at === undefined) return []
    return kind === 'clear'
      ? [{ clear: at }]
      : [{ at, kind: tabKinds.get(kind) ?? 'left', leader: leader === 'none' ? undefined : leader }]
  })
}
function putSpacing(gaps: Element, out: Filling): void {
  const before = points(gaps, 'w:before'),
    after = points(gaps, 'w:after'),
    line = gaps.attributes['w:line'],
    rule = gaps.attributes['w:lineRule'],
    beforeAuto = gaps.attributes['w:beforeAutospacing'],
    afterAuto = gaps.attributes['w:afterAutospacing']
  if (before !== undefined) out.before = before
  if (after !== undefined) out.after = after
  if (beforeAuto !== undefined) out.beforeAuto = isOn(beforeAuto)
  if (afterAuto !== undefined) out.afterAuto = isOn(afterAuto)
  if (line === undefined) return
  out.lineRule = rule === 'exact' || rule === 'atLeast' ? rule : 'auto'
  out.line = (lengthOf(line) ?? 12) / (out.lineRule === 'auto' ? 12 : 1)
}
export function readParagraph(theme: Theme, p: Element | undefined): PartialParagraph {
  if (p === undefined) return {}
  const out: Filling = {}
  const align = valueOf(p, 'w:jc'),
    ind = child(p, 'w:ind'),
    gaps = child(p, 'w:spacing'),
    numbers = child(p, 'w:numPr'),
    outline = wholeOf(valueOf(p, 'w:outlineLvl')),
    borders = child(p, 'w:pBdr'),
    shade = child(p, 'w:shd'),
    tabs = child(p, 'w:tabs')
  if (align !== undefined) out.align = alignments.get(align) ?? 'left'
  const left = points(ind, 'w:left') ?? points(ind, 'w:start'),
    right = points(ind, 'w:right') ?? points(ind, 'w:end'),
    first = points(ind, 'w:firstLine'),
    hanging = points(ind, 'w:hanging')
  if (left !== undefined) out.left = left
  if (right !== undefined) out.right = right
  if (hanging !== undefined) out.first = -hanging
  else if (first !== undefined) out.first = first
  if (gaps !== undefined) putSpacing(gaps, out)
  for (const [name, tag] of flags) {
    const on = switchOf(p, tag)
    if (on !== undefined) out[name] = on
  }
  if (child(p, 'w:framePr') !== undefined) out.framed = true
  if (numbers !== undefined) {
    const list = valueOf(numbers, 'w:numId')
    out.list =
      list === undefined || list === '0'
        ? undefined
        : { list, level: Math.max(0, Math.min(8, wholeOf(valueOf(numbers, 'w:ilvl')) ?? 0)) }
  }
  if (outline !== undefined) out.outline = outline >= 0 && outline < 9 ? outline : undefined
  if (borders !== undefined) out.borders = readBorders(theme, borders)
  if (shade !== undefined) out.fill = colourIn(theme, shade, 'fill')
  if (tabs !== undefined) out.tabChanges = readTabs(tabs)
  return out
}

export function layeredParagraph(under: PartialParagraph, over: PartialParagraph): PartialParagraph {
  const tabChanges =
    under.tabChanges === undefined
      ? over.tabChanges
      : over.tabChanges === undefined
        ? under.tabChanges
        : [...under.tabChanges, ...over.tabChanges]
  return {
    ...under,
    ...over,
    ...(over.borders === undefined || under.borders === undefined
      ? {}
      : { borders: { ...under.borders, ...over.borders } }),
    ...(tabChanges === undefined ? {} : { tabChanges }),
  }
}
export const sameTabPosition = (a: number, b: number): boolean => Math.abs(a - b) < 0.6
export function finishedParagraph(format: PartialParagraph): ParagraphFormat {
  const { tabChanges = [], ...rest } = format
  let tabs: readonly TabStop[] = []
  for (const change of tabChanges)
    tabs =
      'clear' in change
        ? tabs.filter((t) => !sameTabPosition(t.at, change.clear))
        : [...tabs.filter((t) => !sameTabPosition(t.at, change.at)), change]
  return { ...plainParagraph, ...rest, tabs: [...tabs].sort((a, b) => a.at - b.at) }
}
