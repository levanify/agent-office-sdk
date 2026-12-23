import { largest } from '../model/extremes.ts'
import {
  attribute,
  child,
  childrenOf,
  element,
  numberAt,
  orderOf,
  withAttributes,
  withChild,
  writeXml,
  type Element,
} from '@office/ooxml'
import type { Borders, CellStyle, Fill, Font, Line } from '../model/style.ts'
import { writeColour } from './colours.ts'
import type { RuleLooks } from './format-rules.ts'
import { builtInFormats, regionalFormats } from './number-formats.data.ts'
import { formatsIn, readBorders, readFill, readFont, type FileStyles, type RuleLook } from './read-styles.ts'

const on = (name: string, yes: boolean | undefined): Element | undefined => (yes === true ? element(name) : undefined)
const changed = (name: string, yes: boolean | undefined): Element | undefined =>
  yes === undefined ? undefined : element(name, yes ? {} : { val: false })
function writeFont(font: Font): Element {
  return element('font', {}, [
    on('b', font.bold),
    on('i', font.italic),
    on('strike', font.strike),
    font.underline === 'none' ? undefined : element('u', font.underline === 'single' ? {} : { val: font.underline }),
    font.raised === 'none' ? undefined : element('vertAlign', { val: font.raised }),
    element('sz', { val: font.size }),
    font.colour === undefined ? undefined : writeColour('color', font.colour),
    element('name', { val: font.name }),
    element('family', { val: 2 }),
    font.scheme === undefined ? undefined : element('scheme', { val: font.scheme }),
  ])
}
function writeFill(fill: Fill, forRule = false): Element {
  if (fill.pattern === 'gradient')
    return element('fill', {}, [
      element('gradientFill', { degree: 90 }, [
        element('stop', { position: 0 }, [writeColour('color', fill.colour ?? white)]),
        element('stop', { position: 1 }, [writeColour('color', fill.back ?? fill.colour ?? white)]),
      ]),
    ])
  if (forRule && fill.pattern === 'solid')
    return element('fill', {}, [
      element('patternFill', {}, [fill.colour === undefined ? undefined : writeColour('bgColor', fill.colour)]),
    ])
  const back = fill.back ?? (fill.pattern === 'solid' && fill.colour !== undefined ? system : undefined)
  return element('fill', {}, [
    element('patternFill', { patternType: fill.pattern }, [
      fill.colour === undefined ? undefined : writeColour('fgColor', fill.colour),
      back === undefined
        ? undefined
        : 'indexed' in back
          ? element('bgColor', { indexed: back.indexed })
          : writeColour('bgColor', back),
    ]),
  ])
}
const white = { auto: true } as const,
  system = { indexed: 64 } as const
function writeBorders(borders: Borders): Element {
  const line = (name: string, side: Line | undefined): Element =>
    element(
      name,
      { style: side === undefined || side.kind === 'none' ? undefined : side.kind },
      side === undefined || side.kind === 'none' || side.colour === undefined
        ? []
        : [writeColour('color', side.colour)],
    )
  return element(
    'border',
    { diagonalUp: borders.up === true ? true : undefined, diagonalDown: borders.down === true ? true : undefined },
    [
      line('left', borders.left),
      line('right', borders.right),
      line('top', borders.top),
      line('bottom', borders.bottom),
      line('diagonal', borders.diagonal),
    ],
  )
}
function writeAlignment({ alignment: a }: CellStyle): Element | undefined {
  const next = element('alignment', {
    horizontal: a.across === 'general' ? undefined : a.across,
    vertical: a.down === 'bottom' ? undefined : a.down,
    textRotation: a.turn === 0 ? undefined : a.turn,
    wrapText: a.wrap ? true : undefined,
    indent: a.indent === 0 ? undefined : a.indent,
    shrinkToFit: a.shrink ? true : undefined,
  })
  return Object.keys(next.attributes).length === 0 ? undefined : next
}
function writeRuleStyle(look: RuleLook, formatId: number | undefined): Element {
  const { font, fill, borders } = look,
    colour = look.fontColour ?? (font?.colour === undefined ? undefined : { rgb: font.colour })
  const changes =
    font === undefined && colour === undefined
      ? []
      : [
          element('font', {}, [
            changed('b', font?.bold),
            changed('i', font?.italic),
            changed('strike', font?.strike),
            font?.underline === undefined
              ? undefined
              : element('u', font.underline === 'single' ? {} : { val: font.underline }),
            colour === undefined
              ? undefined
              : 'rgb' in colour
                ? element('color', { rgb: `FF${colour.rgb.slice(-6)}` })
                : writeColour('color', colour),
          ]),
        ]
  return element('dxf', {}, [
    ...changes,
    look.numberFormat === undefined
      ? undefined
      : element('numFmt', { numFmtId: formatId ?? 0, formatCode: look.numberFormat }),
    fill === undefined ? undefined : writeFill(fill, true),
    borders === undefined ? undefined : writeBorders(borders),
  ])
}

const text = (value: unknown): string =>
  JSON.stringify(value, (_, v: unknown) =>
    typeof v === 'object' && v !== null && !Array.isArray(v)
      ? Object.fromEntries(Object.entries(v).sort(([a], [b]) => (a < b ? -1 : 1)))
      : v,
  )
const meaning = ({ fromFile: _fromFile, ...style }: CellStyle): string => text(style)
class Listed {
  readonly #items: Element[]
  readonly #known: Map<string, number>
  readonly first: number
  constructor(items: readonly Element[], keys: readonly string[]) {
    this.#items = [...items]
    this.first = items.length
    this.#known = new Map(keys.map((k, i): readonly [string, number] => [k, i]).reverse())
  }
  get items(): readonly Element[] {
    return this.#items
  }
  numberOf(key: string, make: () => Element): number {
    const known = this.#known.get(key)
    if (known !== undefined) return known
    this.#known.set(key, this.#items.length)
    return this.#items.push(make()) - 1
  }
}

export class StyleWriter implements RuleLooks {
  readonly #tree: Element
  readonly #fonts: Listed
  readonly #fills: Listed
  readonly #borders: Listed
  readonly #xfs: Listed
  readonly #looks: Listed
  readonly #formats: Map<string, number>
  readonly #newFormats: Element[] = []
  readonly #declared: Set<number>
  #lastFormat: number
  readonly #before: FileStyles
  readonly #given: readonly CellStyle[]
  readonly #numbers: number[] = []
  readonly #own: boolean
  constructor(tree: Element, before: FileStyles, given: readonly CellStyle[], own: boolean) {
    const list = (name: string, item: string): readonly Element[] => childrenOf(child(tree, name), item),
      fonts = list('fonts', 'font'),
      fills = list('fills', 'fill'),
      borders = list('borders', 'border')
    this.#tree = tree
    this.#before = before
    this.#given = given
    this.#own = own
    this.#fonts = new Listed(
      fonts,
      fonts.map((f) => text(readFont(f))),
    )
    this.#fills = new Listed(
      fills,
      fills.map((f) => text(readFill(f))),
    )
    this.#borders = new Listed(
      borders,
      borders.map((b) => text(readBorders(b))),
    )
    this.#xfs = new Listed(list('cellXfs', 'xf'), before.styles.map(meaning))
    this.#looks = new Listed(list('dxfs', 'dxf'), before.ruleStyles.map(text))
    const formats = formatsIn(tree)
    this.#formats = new Map([...formats].map(([id, code]): readonly [string, number] => [code, id]).reverse())
    this.#lastFormat = largest(formats.keys(), 163)
    this.#declared = new Set(list('numFmts', 'numFmt').map((f) => numberAt(f, 'numFmtId') ?? 0))
  }
  get changed(): boolean {
    return (
      this.#xfs.items.length > this.#xfs.first ||
      this.#looks.items.length > this.#looks.first ||
      (this.#before.empty === true && this.#numbers.length > 0)
    )
  }
  readonly number = (n: number): number => {
    const known = this.#numbers[n]
    if (known !== undefined) return known
    const style = this.#given[n] ?? this.#given[0],
      was = this.#before.styles[n],
      next =
        style === undefined
          ? 0
          : was !== undefined && meaning(was) === meaning(style)
            ? n
            : this.#xfs.numberOf(meaning(style), () => this.#xf(style))
    this.#numbers[n] = next
    return next
  }
  readonly numberOf = (look: RuleLook, base: number | undefined): number => {
    const was = base === undefined || !this.#own ? undefined : this.#before.ruleStyles[base],
      key = text(look)
    if (base !== undefined && was !== undefined && text(was) === key) return base
    return this.#looks.numberOf(key, () =>
      writeRuleStyle(look, look.numberFormat === undefined ? undefined : this.#format(look.numberFormat)),
    )
  }
  #format(code: string): number {
    const known = this.#formats.get(code)
    if (known !== undefined && (this.#declared.has(known) || !regionalFormats.has(known))) return known
    const id = known ?? ++this.#lastFormat
    this.#formats.set(code, id)
    this.#declared.add(id)
    this.#newFormats.push(element('numFmt', { numFmtId: id, formatCode: code }))
    return id
  }
  #xf(style: CellStyle): Element {
    const old = this.#own && style.fromFile !== undefined ? this.#xfs.items[style.fromFile] : undefined,
      was = this.#own && style.fromFile !== undefined ? this.#before.styles[style.fromFile] : undefined,
      same = (a: unknown, b: unknown): boolean => was !== undefined && text(a) === text(b)
    const fontId = same(style.font, was?.font)
        ? (numberAt(old, 'fontId') ?? 0)
        : this.#fonts.numberOf(text(style.font), () => writeFont(style.font)),
      fillId = same(style.fill, was?.fill)
        ? (numberAt(old, 'fillId') ?? 0)
        : this.#fills.numberOf(text(style.fill), () => writeFill(style.fill))
    const borderId = same(style.borders, was?.borders)
        ? (numberAt(old, 'borderId') ?? 0)
        : this.#borders.numberOf(text(style.borders), () => writeBorders(style.borders)),
      numFmtId = same(style.numberFormat, was?.numberFormat)
        ? (numberAt(old, 'numFmtId') ?? 0)
        : this.#format(style.numberFormat)
    const named = style.named === was?.named ? (numberAt(old, 'xfId') ?? 0) : this.#named(style.named),
      alignment = same(style.alignment, was?.alignment) ? child(old, 'alignment') : writeAlignment(style),
      guarded = style.locked && !style.hidden
    const guard =
      was !== undefined && was.locked === style.locked && was.hidden === style.hidden
        ? child(old, 'protection')
        : guarded
          ? undefined
          : element('protection', { locked: style.locked ? undefined : false, hidden: style.hidden ? true : undefined })
    return element(
      'xf',
      {
        numFmtId,
        fontId,
        fillId,
        borderId,
        xfId: named,
        quotePrefix: style.quoted === true ? true : undefined,
        applyNumberFormat: numFmtId > 0 ? true : undefined,
        applyFont: fontId > 0 ? true : undefined,
        applyFill: fillId > 0 ? true : undefined,
        applyBorder: borderId > 0 ? true : undefined,
        applyAlignment: alignment === undefined ? undefined : true,
        applyProtection: guard === undefined ? undefined : true,
      },
      [alignment, guard],
    )
  }
  #named(name: string | undefined): number {
    const all = childrenOf(child(this.#tree, 'cellStyles'), 'cellStyle'),
      found = all.find((s) => attribute(s, 'name') === (name ?? 'Normal'))
    return numberAt(found, 'xfId') ?? 0
  }
  written(): string {
    const order = orderOf('s:CT_Stylesheet'),
      put = (tree: Element, name: string, listed: Listed): Element =>
        listed.items.length === listed.first
          ? tree
          : withChild(
              tree,
              {
                ...withAttributes(child(tree, name) ?? element(name), { count: listed.items.length }),
                children: listed.items,
              },
              order,
            )
    const lists: readonly (readonly [string, Listed])[] = [
        ['fonts', this.#fonts],
        ['fills', this.#fills],
        ['borders', this.#borders],
        ['cellXfs', this.#xfs],
        ['dxfs', this.#looks],
      ],
      next = lists.reduce((tree, [name, listed]) => put(tree, name, listed), this.#tree)
    const formats = child(next, 'numFmts') ?? element('numFmts'),
      all = [...childrenOf(formats, 'numFmt'), ...this.#newFormats]
    return writeXml(
      this.#newFormats.length === 0
        ? next
        : withChild(next, { ...withAttributes(formats, { count: all.length }), children: all }, order),
    )
  }
}

export function firstStyles(normal: CellStyle): string {
  const built = [...builtInFormats].find(([, code]) => code === normal.numberFormat)?.[0] ?? 164,
    xf = { numFmtId: built, fontId: 0, fillId: 0, borderId: 0 }
  return writeXml(
    element('styleSheet', { xmlns: 'http://schemas.openxmlformats.org/spreadsheetml/2006/main' }, [
      built === 164 || regionalFormats.has(built)
        ? element('numFmts', { count: 1 }, [element('numFmt', { numFmtId: built, formatCode: normal.numberFormat })])
        : undefined,
      element('fonts', { count: 1 }, [writeFont(normal.font)]),
      element('fills', { count: 2 }, [writeFill({ pattern: 'none' }), writeFill({ pattern: 'gray125' })]),
      element('borders', { count: 1 }, [writeBorders({})]),
      element('cellStyleXfs', { count: 1 }, [element('xf', xf)]),
      element('cellXfs', { count: 1 }, [element('xf', { ...xf, xfId: 0 })]),
      element('cellStyles', { count: 1 }, [element('cellStyle', { name: 'Normal', xfId: 0, builtinId: 0 })]),
      element('dxfs', { count: 0 }),
      element('tableStyles', {
        count: 0,
        defaultTableStyle: 'TableStyleMedium2',
        defaultPivotStyle: 'PivotStyleLight16',
      }),
    ]),
  )
}
