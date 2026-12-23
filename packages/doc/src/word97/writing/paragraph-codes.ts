import { attribute, child, type Element } from '@office/ooxml'
import { readBorders } from '../../model/lines.ts'
import { readParagraph, type PartialParagraph, type TabChange } from '../../model/paragraph-format.ts'
import { switchOf, twips, valueOf, wholeOf } from '../../model/tree.ts'
import { alignments, paragraph, paragraphBorders, paragraphFlags, tabAligns, tabLeaders } from '../codes.data.ts'
import { code, codeWord, four, two, type Codes } from './bytes.ts'
import { newLine, oldLine, shadeCodes, shadeOf } from './line-codes.ts'
import type { Naming } from './run-codes.ts'

const flagNames: ReadonlyMap<string, keyof PartialParagraph> = new Map<string, keyof PartialParagraph>([
    ['w:contextualSpacing', 'contextual'],
    ['w:keepNext', 'keepNext'],
    ['w:keepLines', 'keepLines'],
    ['w:pageBreakBefore', 'pageBreakBefore'],
    ['w:widowControl', 'widows'],
    ['w:suppressLineNumbers', 'suppressLineNumbers'],
    ['w:snapToGrid', 'snaps'],
    ['w:bidi', 'rightToLeft'],
    ['w:suppressAutoHyphens', 'noHyphens'],
  ]),
  mostTabs = 40,
  sideNames = {
    'w:top': 'top',
    'w:left': 'left',
    'w:bottom': 'bottom',
    'w:right': 'right',
    'w:between': 'between',
  } as const
const leaderNumbers: ReadonlyMap<string, number> = new Map(tabLeaders.map((name, i) => [name, i]))
function tabCodes(changes: readonly TabChange[]): Codes {
  const gone = changes.flatMap((one) => ('clear' in one ? [twips(one.clear)] : [])).slice(0, mostTabs),
    stops = changes.flatMap((one) => ('clear' in one ? [] : [one])).slice(0, mostTabs)
  gone.sort((a, b) => a - b)
  stops.sort((a, b) => a.at - b.at)
  return changes.length === 0
    ? []
    : code(
        paragraph.tabs,
        gone.length,
        ...gone.flatMap(two),
        stops.length,
        ...stops.flatMap(({ at }) => two(twips(at))),
        ...stops.map(
          ({ kind, leader }) =>
            Math.max(
              0,
              tabAligns.findIndex((name) => name === kind),
            ) |
            ((leaderNumbers.get(leader ?? 'none') ?? 0) << 3),
        ),
      )
}
export function layoutCodes(look: PartialParagraph): Codes {
  const out: number[] = [],
    say = (codes: Codes): void => {
      out.push(...codes)
    },
    both = (old: number, now: number, value: number): void => {
      say(codeWord(old, value))
      say(codeWord(now, value))
    },
    turned = look.rightToLeft === true
  for (const [number, name] of paragraphFlags) {
    const key = flagNames.get(name),
      on = key === undefined ? undefined : look[key]
    if (typeof on === 'boolean') say(code(number, on ? 1 : 0))
  }
  if (look.align !== undefined) {
    const number = Math.max(
      0,
      alignments.findIndex((name) => name === look.align),
    )
    say(code(paragraph.sideAlign, turned && number === 0 ? 2 : turned && number === 2 ? 0 : number))
    say(code(paragraph.align, number))
  }
  if (look.left !== undefined) both(turned ? paragraph.oldRight : paragraph.oldLeft, paragraph.left, twips(look.left))
  if (look.right !== undefined)
    both(turned ? paragraph.oldLeft : paragraph.oldRight, paragraph.right, twips(look.right))
  if (look.first !== undefined) both(paragraph.oldFirst, paragraph.first, twips(look.first))
  if (look.line !== undefined) {
    const isShare = look.lineRule === 'auto' || look.lineRule === undefined,
      value = isShare ? Math.round(look.line * 240) : twips(look.line) * (look.lineRule === 'exact' ? -1 : 1)
    say(code(paragraph.line, ...two(value), ...two(isShare ? 1 : 0)))
  }
  if (look.before !== undefined) say(codeWord(paragraph.before, twips(look.before)))
  if (look.after !== undefined) say(codeWord(paragraph.after, twips(look.after)))
  if (look.beforeAuto !== undefined) say(code(paragraph.beforeAuto, look.beforeAuto ? 1 : 0))
  if (look.afterAuto !== undefined) say(code(paragraph.afterAuto, look.afterAuto ? 1 : 0))
  if ('outline' in look) say(code(paragraph.outline, look.outline ?? 9))
  if ('fill' in look) {
    const shade = shadeCodes(look.fill)
    say(code(paragraph.shade, ...shade.old))
    say(code(paragraph.trueShade, ...shade.now))
  }
  if (look.borders !== undefined)
    for (const [name, old, now] of paragraphBorders) {
      const side = name === 'w:bar' ? undefined : sideNames[name]
      if (side === undefined || !(side in look.borders)) continue
      say(code(old, ...oldLine(look.borders[side])))
      say(code(now, ...newLine(look.borders[side])))
    }
  if (look.tabChanges !== undefined) say(tabCodes(look.tabChanges))
  return out
}
export interface ListPlaces {
  readonly number: (list: string) => number | undefined
  readonly level: (list: string, style: string) => number
}
export function paragraphCodes(
  properties: Element | undefined,
  { theme }: Naming,
  lists: ListPlaces,
  style?: string,
): Codes {
  if (properties === undefined) return []
  const { fill: _, borders: __, ...look } = readParagraph(theme, properties),
    lines = child(properties, 'w:pBdr'),
    shade = shadeOf(theme, child(properties, 'w:shd')),
    place = child(properties, 'w:numPr'),
    list = valueOf(place, 'w:numId'),
    level =
      wholeOf(valueOf(place, 'w:ilvl')) ??
      (list === undefined || style === undefined ? undefined : lists.level(list, style))
  return [
    ...listCodes(list, level, lists),
    ...layoutCodes({ ...look, ...(lines === undefined ? {} : { borders: readBorders(theme, lines) }) }),
    ...paragraphFlags.flatMap(([number, name]) => {
      const on = flagNames.has(name) ? undefined : switchOf(properties, name)
      return on === undefined ? [] : code(number, on ? 1 : 0)
    }),
    ...(shade === undefined
      ? []
      : [...code(paragraph.shade, ...shade.old), ...code(paragraph.trueShade, ...shade.now)]),
    ...frameCodes(child(properties, 'w:framePr')),
  ]
}
function listCodes(list: string | undefined, level: number | undefined, lists: ListPlaces): Codes {
  const number = list === undefined ? undefined : list === '0' ? 0 : lists.number(list)
  return [
    ...(level === undefined && number === undefined ? [] : code(paragraph.level, Math.max(0, Math.min(8, level ?? 0)))),
    ...(number === undefined ? [] : codeWord(paragraph.list, number)),
  ]
}
const alignedX: ReadonlyMap<string, number> = new Map([
    ['left', 0],
    ['center', -4],
    ['right', -8],
    ['inside', -12],
    ['outside', -16],
  ]),
  alignedY: ReadonlyMap<string, number> = new Map([
    ['inline', 0],
    ['top', -4],
    ['center', -8],
    ['bottom', -12],
    ['inside', -16],
    ['outside', -20],
  ]),
  sides: readonly string[] = ['text', 'margin', 'page'],
  sidesDown: readonly string[] = ['margin', 'page', 'text'],
  wraps: readonly string[] = ['auto', 'notBeside', 'around', 'none', 'tight', 'through']
function frameCodes(frame: Element | undefined): Codes {
  if (frame === undefined) return []
  const said = (name: string): string | undefined => attribute(frame, name),
    whole = (name: string): number | undefined => wholeOf(said(name)),
    height = whole('w:h'),
    drop = said('w:dropCap'),
    each: readonly (readonly [number, number | undefined])[] = [
      [paragraph.frameX, alignedX.get(said('w:xAlign') ?? '') ?? whole('w:x')],
      [paragraph.frameY, alignedY.get(said('w:yAlign') ?? '') ?? whole('w:y')],
      [paragraph.frameWidth, whole('w:w')],
      [
        paragraph.frameHeight,
        height === undefined ? undefined : (height & 0x7fff) | (said('w:hRule') === 'exact' ? 0 : 0x8000),
      ],
      [paragraph.frameGapX, whole('w:hSpace')],
      [paragraph.frameGapY, whole('w:vSpace')],
    ]
  return [
    ...code(
      paragraph.frameFrom,
      (Math.max(0, sides.indexOf(said('w:hAnchor') ?? 'text')) << 6) |
        (Math.max(0, sidesDown.indexOf(said('w:vAnchor') ?? 'text')) << 4),
    ),
    ...each.flatMap(([number, value]) => (value === undefined ? [] : codeWord(number, value))),
    ...code(paragraph.frameWrap, Math.max(0, wraps.indexOf(said('w:wrap') ?? 'around'))),
    ...(drop === 'drop' || drop === 'margin'
      ? codeWord(paragraph.dropCap, (drop === 'drop' ? 1 : 2) | (Math.max(1, whole('w:lines') ?? 3) << 3))
      : []),
  ]
}
export const tablePlaceCodes = (depth: number): Codes =>
  depth === 0 ? [] : [...code(paragraph.inTable, 1), ...code(paragraph.depth, ...four(depth))]
