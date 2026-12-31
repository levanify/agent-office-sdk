import { Schema } from 'effect'
import { at, attribute, child, childrenOf, elementsOf, flagAt, numberAt, type Element } from '@office/ooxml'
import { CellStyle, Borders, Fill, plainStyle } from '../model/style.ts'
import { RuleStyle } from '../model/sheet-parts.ts'
import type { Theme } from '../model/workbook.ts'
import { plainColour } from '../model/plain-colour.ts'
import { readColour } from './colours.ts'
import { builtInFormats } from './number-formats.data.ts'
const readCellStyle = Schema.decodeUnknownSync(CellStyle)
const codeOr = (code: string | undefined, usual: string): string => (code === undefined || code === '' ? usual : code)

export interface FileStyles {
  readonly styles: readonly CellStyle[]
  readonly ruleStyles: readonly RuleLook[]
  readonly fonts: number
  readonly empty?: boolean
}
export type RuleLook = typeof RuleStyle.Type

export function flagIn(parent: Element | undefined, name: string): boolean {
  const e = child(parent, name)
  return e !== undefined && (flagAt(e, 'val') ?? true)
}
function underline(parent: Element): string {
  const e = child(parent, 'u')
  return e === undefined ? 'none' : (attribute(e, 'val') ?? 'single')
}
const optional = (name: string, value: unknown): Readonly<Record<string, unknown>> =>
  value === undefined ? {} : { [name]: value }

export function readFont(e: Element): unknown {
  const raised = attribute(child(e, 'vertAlign'), 'val'),
    scheme = attribute(child(e, 'scheme'), 'val')
  return {
    name: attribute(child(e, 'name'), 'val') ?? 'Calibri',
    size: numberAt(child(e, 'sz'), 'val') ?? 11,
    bold: flagIn(e, 'b'),
    italic: flagIn(e, 'i'),
    strike: flagIn(e, 'strike'),
    underline: underline(e),
    raised: raised === 'superscript' || raised === 'subscript' ? raised : 'none',
    ...optional('colour', readColour(child(e, 'color'))),
    ...optional('scheme', scheme === 'major' || scheme === 'minor' ? scheme : undefined),
  }
}
export function readFill(e: Element | undefined, forRule = false): Fill {
  const gradient = child(e, 'gradientFill')
  if (gradient !== undefined) {
    const stops = childrenOf(gradient, 'stop')
    return Schema.decodeUnknownSync(Fill)({
      pattern: 'gradient',
      ...optional('colour', readColour(child(stops[0], 'color'))),
      ...optional('back', readColour(child(stops.at(-1), 'color'))),
    })
  }
  const plain = child(e, 'patternFill'),
    pattern = attribute(plain, 'patternType') ?? (forRule && plain !== undefined ? 'solid' : 'none'),
    front = readColour(child(plain, 'fgColor')),
    back = readColour(child(plain, 'bgColor'))
  if (forRule && pattern === 'solid')
    return Schema.decodeUnknownSync(Fill)({ pattern, ...optional('colour', back ?? front) })
  return Schema.decodeUnknownSync(Fill)({
    pattern,
    ...optional('colour', front),
    ...optional('back', pattern === 'solid' && back !== undefined && 'auto' in back ? undefined : back),
  })
}
export function readBorders(e: Element | undefined): Borders {
  const line = (...names: readonly string[]): unknown => {
    const side = names.map((n) => child(e, n)).find((s) => s !== undefined),
      kind = attribute(side, 'style')
    return side === undefined || kind === undefined || kind === 'none'
      ? undefined
      : { kind, ...optional('colour', readColour(child(side, 'color'))) }
  }
  const diagonal = line('diagonal')
  return Schema.decodeUnknownSync(Borders)({
    ...optional('left', line('left', 'start')),
    ...optional('right', line('right', 'end')),
    ...optional('top', line('top')),
    ...optional('bottom', line('bottom')),
    ...optional('diagonal', diagonal),
    ...optional('up', flagAt(e, 'diagonalUp')),
    ...optional('down', flagAt(e, 'diagonalDown')),
  })
}
export function readAlignment(e: Element | undefined): unknown {
  return {
    across: attribute(e, 'horizontal') ?? 'general',
    down: attribute(e, 'vertical') ?? 'bottom',
    wrap: flagAt(e, 'wrapText') ?? false,
    shrink: flagAt(e, 'shrinkToFit') ?? false,
    indent: numberAt(e, 'indent') ?? 0,
    turn: numberAt(e, 'textRotation') ?? 0,
  }
}
export function formatsIn(tree: Element | undefined): ReadonlyMap<number, string> {
  return new Map([
    ...builtInFormats,
    ...childrenOf(child(tree, 'numFmts'), 'numFmt').map((e): readonly [number, string] => [
      numberAt(e, 'numFmtId') ?? -1,
      codeOr(attribute(e, 'formatCode'), 'General'),
    ]),
  ])
}
export function readRuleStyle(dxf: Element, theme: Theme): RuleLook {
  const font = child(dxf, 'font'),
    fill = child(dxf, 'fill'),
    border = child(dxf, 'border'),
    format = attribute(child(dxf, 'numFmt'), 'formatCode'),
    colour = readColour(child(font, 'color')),
    under = font === undefined ? 'none' : underline(font)
  const flag = (name: string, as: string): Readonly<Record<string, unknown>> =>
    child(font, name) === undefined ? {} : { [as]: flagIn(font, name) }
  const change = {
    ...flag('b', 'bold'),
    ...flag('i', 'italic'),
    ...flag('strike', 'strike'),
    ...(child(font, 'u') === undefined
      ? {}
      : { underline: under.startsWith('double') ? 'double' : under === 'none' ? 'none' : 'single' }),
    ...optional('colour', plainColour(colour, theme)),
  }
  return Schema.decodeUnknownSync(RuleStyle)({
    ...(Object.keys(change).length === 0 ? {} : { font: change }),
    ...optional('fontColour', colour),
    ...optional('fill', fill === undefined ? undefined : readFill(fill, true)),
    ...optional('borders', border === undefined ? undefined : readBorders(border)),
    ...optional('numberFormat', format),
  })
}

export function readStyles(tree: Element | undefined, theme: Theme): FileStyles {
  if (tree === undefined) return { styles: [plainStyle()], ruleStyles: [], fonts: 0 }
  const formats = formatsIn(tree),
    fonts = childrenOf(child(tree, 'fonts'), 'font').map(readFont),
    fills = childrenOf(child(tree, 'fills'), 'fill').map((f) => readFill(f)),
    borders = childrenOf(child(tree, 'borders'), 'border').map(readBorders)
  const names = new Map(
    childrenOf(child(tree, 'cellStyles'), 'cellStyle')
      .map((s): readonly [number, string] => [numberAt(s, 'xfId') ?? 0, attribute(s, 'name') ?? 'Normal'])
      .reverse(),
  )
  const styles = childrenOf(child(tree, 'cellXfs'), 'xf').map((xf, fromFile) => {
    const guard = child(xf, 'protection'),
      named = names.get(numberAt(xf, 'xfId') ?? 0)
    return readCellStyle({
      numberFormat: formats.get(numberAt(xf, 'numFmtId') ?? 0) ?? 'General',
      font: fonts[numberAt(xf, 'fontId') ?? 0] ?? fonts[0] ?? plainStyle().font,
      fill: fills[numberAt(xf, 'fillId') ?? 0] ?? { pattern: 'none' },
      borders: borders[numberAt(xf, 'borderId') ?? 0] ?? {},
      alignment: readAlignment(child(xf, 'alignment')),
      locked: flagAt(guard, 'locked') ?? true,
      hidden: flagAt(guard, 'hidden') ?? false,
      ...optional('named', named === 'Normal' ? undefined : named),
      fromFile,
      ...(flagAt(xf, 'quotePrefix') === true ? { quoted: true } : {}),
    })
  })
  const ruleStyles = elementsOf(at(tree, 'dxfs') ?? tree)
    .filter((e) => e.name === 'dxf')
    .map((e) => readRuleStyle(e, theme))
  return { styles: styles.length === 0 ? [plainStyle()] : styles, ruleStyles, fonts: fonts.length }
}
