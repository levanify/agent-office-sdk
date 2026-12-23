import { element, type Element } from '@office/ooxml'
import { put, setting } from '../model/tree.ts'
import type { Setting, Settings } from './changes.ts'
import {
  alignments,
  paragraph as codes,
  paragraphBorders,
  paragraphFlags,
  tabAligns,
  tabLeaders,
} from './codes.data.ts'
import { borderAt, oldShadeAt, shadeAt } from './lines-and-colours.ts'

type Value = Setting['value']
const flags: ReadonlyMap<number, string> = new Map(paragraphFlags),
  borders: ReadonlyMap<number, string> = new Map(
    paragraphBorders.flatMap(([name, old, now]) => [[old, name] as const, [now, name] as const]),
  )
const turned: ReadonlyMap<string, string> = new Map([
  ['left', 'right'],
  ['right', 'left'],
])
export interface TablePlace {
  readonly depth: number
  readonly rowEnd: boolean
  readonly cellEnd: boolean
}
export function tablePlace(settings: Settings): TablePlace {
  const said = (code: number): Value | undefined => settings.findLast((one) => one.code === code)?.value,
    on = (code: number): boolean => (said(code)?.byte(0) ?? 0) !== 0,
    depth = said(codes.depth)?.integer(0) ?? (on(codes.inTable) ? 1 : 0)
  return {
    depth: on(codes.inTable) || depth > 0 ? Math.max(1, depth) : 0,
    rowEnd: on(codes.rowEnd) || on(codes.innerRowEnd),
    cellEnd: on(codes.innerCell),
  }
}
function tabsIn(settings: Settings): readonly Element[] {
  const stops = new Map<number, Element>()
  for (const { code, value } of settings) {
    if (code !== codes.tabs && code !== codes.newTabs) continue
    if (value.length === 0) continue
    const gone = value.byte(0),
      added = 1 + gone * (code === codes.newTabs ? 4 : 2)
    if (!value.holds(1, 2 * gone) || !value.holds(added, 1)) continue
    for (let i = 0; i < gone; i++) {
      const at = value.short(1 + 2 * i)
      stops.set(at, element('w:tab', { 'w:val': 'clear', 'w:pos': at }))
    }
    const count = value.byte(added)
    if (!value.holds(added + 1, 3 * count)) continue
    for (let i = 0; i < count; i++) {
      const at = value.short(added + 1 + 2 * i),
        about = value.byte(added + 1 + 2 * count + i)
      stops.set(
        at,
        element('w:tab', {
          'w:val': tabAligns[about & 7] ?? 'left',
          'w:leader': tabLeaders[(about >> 3) & 7] ?? 'none',
          'w:pos': at,
        }),
      )
    }
  }
  return [...stops].toSorted(([a], [b]) => a - b).map(([, tab]) => tab)
}
export function paragraphProperties(settings: Settings, lists: ReadonlySet<number>, style?: string): Element {
  let out = element('w:pPr')
  const spacing: Record<string, string> = {},
    indent: Record<string, string> = {},
    list: Record<string, number> = {},
    frame: Record<string, string> = {},
    lines = new Map<string, Element>()
  const reversed = settings.some((one) => one.code === 0x2441 && one.value.byte(0) !== 0)
  const each = ({ code, value }: Setting): void => {
    const flag = flags.get(code),
      border = borders.get(code)
    if (flag !== undefined) {
      out = put(out, value.byte(0) === 0 ? setting(flag, '0') : element(flag))
      return
    }
    if (border !== undefined) {
      const line = borderAt(border, value)
      if (line !== undefined) lines.set(border, line)
      return
    }
    switch (code) {
      case codes.sideAlign:
      case codes.align: {
        const said = alignments[value.byte(0)] ?? 'left'
        out = put(out, setting('w:jc', code === codes.sideAlign && reversed ? (turned.get(said) ?? said) : said))
        return
      }
      case codes.outline:
        out = put(out, setting('w:outlineLvl', Math.min(9, value.byte(0))))
        return
      case codes.level:
        list['w:ilvl'] = Math.min(8, value.byte(0))
        return
      case codes.list:
        list['w:numId'] = lists.has(value.word(0)) ? value.word(0) : 0
        return
      case codes.left:
      case codes.oldLeft:
        indent[code === codes.oldLeft && reversed ? 'w:right' : 'w:left'] = String(value.short(0))
        return
      case codes.right:
      case codes.oldRight:
        indent[code === codes.oldRight && reversed ? 'w:left' : 'w:right'] = String(value.short(0))
        return
      case codes.first:
      case codes.oldFirst: {
        const by = value.short(0)
        delete indent[by < 0 ? 'w:firstLine' : 'w:hanging']
        indent[by < 0 ? 'w:hanging' : 'w:firstLine'] = String(Math.abs(by))
        return
      }
      case codes.line: {
        const by = value.short(0)
        spacing['w:line'] = String(Math.abs(by))
        spacing['w:lineRule'] = value.short(2) !== 0 ? 'auto' : by < 0 ? 'exact' : 'atLeast'
        return
      }
      case codes.before:
        spacing['w:before'] = String(value.word(0))
        return
      case codes.after:
        spacing['w:after'] = String(value.word(0))
        return
      case codes.beforeAuto:
        spacing['w:beforeAutospacing'] = value.byte(0) === 0 ? '0' : '1'
        return
      case codes.afterAuto:
        spacing['w:afterAutospacing'] = value.byte(0) === 0 ? '0' : '1'
        return
      case codes.shade:
      case codes.trueShade: {
        const shade = code === codes.shade ? oldShadeAt(value) : shadeAt(value)
        if (shade !== undefined) out = put(out, shade)
        return
      }
      default:
        Object.assign(frame, frameSetting(code, value))
    }
  }
  for (const one of settings) each(one)
  if (style !== undefined) out = put(out, setting('w:pStyle', style))
  const attributes = (name: string, said: Readonly<Record<string, string>>): void => {
    if (Object.keys(said).length > 0) out = put(out, element(name, said))
  }
  attributes('w:spacing', spacing)
  attributes('w:ind', indent)
  if (frame['w:w'] !== undefined || frame['w:dropCap'] !== undefined || frame['w:x'] !== undefined)
    attributes('w:framePr', frame)
  if (Object.keys(list).length > 0)
    out = put(
      out,
      element(
        'w:numPr',
        {},
        ['w:ilvl', 'w:numId'].flatMap((name) => {
          const said = list[name]
          return said === undefined ? [] : [setting(name, said)]
        }),
      ),
    )
  if (lines.size > 0)
    out = put(
      out,
      element(
        'w:pBdr',
        {},
        paragraphBorders.flatMap(([name]) => lines.get(name) ?? []),
      ),
    )
  const tabs = tabsIn(settings)
  return tabs.length === 0 ? out : put(out, element('w:tabs', {}, tabs))
}
const sides = ['text', 'margin', 'page'] as const,
  sidesDown = ['margin', 'page', 'text'] as const,
  wraps = ['auto', 'notBeside', 'around', 'none', 'tight', 'through'] as const
const alignedX: ReadonlyMap<number, string> = new Map([
    [-4, 'center'],
    [-8, 'right'],
    [-12, 'inside'],
    [-16, 'outside'],
  ]),
  alignedY: ReadonlyMap<number, string> = new Map([
    [-4, 'top'],
    [-8, 'center'],
    [-12, 'bottom'],
    [-16, 'inside'],
    [-20, 'outside'],
  ])
function frameSetting(code: number, value: Value): Readonly<Record<string, string>> {
  switch (code) {
    case codes.frameX: {
      const side = alignedX.get(value.short(0))
      return side === undefined ? { 'w:x': String(value.short(0)) } : { 'w:xAlign': side }
    }
    case codes.frameY: {
      const side = alignedY.get(value.short(0))
      return side === undefined ? { 'w:y': String(value.short(0)) } : { 'w:yAlign': side }
    }
    case codes.frameWidth:
      return { 'w:w': String(value.word(0)) }
    case codes.frameHeight: {
      const said = value.word(0)
      return { 'w:h': String(said & 0x7fff), 'w:hRule': (said & 0x8000) === 0 ? 'exact' : 'atLeast' }
    }
    case codes.frameGapX:
      return { 'w:hSpace': String(value.word(0)) }
    case codes.frameGapY:
      return { 'w:vSpace': String(value.word(0)) }
    case codes.frameWrap:
      return { 'w:wrap': wraps[value.byte(0)] ?? 'around' }
    case codes.frameFrom: {
      const said = value.byte(0)
      return { 'w:hAnchor': sides[(said >> 6) & 3] ?? 'text', 'w:vAnchor': sidesDown[(said >> 4) & 3] ?? 'text' }
    }
    case codes.dropCap: {
      const said = value.byte(0)
      return (said & 7) === 0
        ? {}
        : { 'w:dropCap': (said & 7) === 1 ? 'drop' : 'margin', 'w:lines': String(Math.max(1, said >> 3)) }
    }
    default:
      return {}
  }
}
