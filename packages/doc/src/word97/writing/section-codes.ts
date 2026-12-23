import { attribute, child, childrenOf, type Element } from '@office/ooxml'
import { readBorders } from '../../model/lines.ts'
import type { Theme } from '../../model/theme.ts'
import { isOn, lengthOf, switchOf, twips, valueOf, wholeOf } from '../../model/tree.ts'
import { numberFormats, section, sectionBorders, sectionStarts, verticals } from '../codes.data.ts'
import { code, codeWord, four, two, type Codes } from './bytes.ts'
import { newLine, oldLine } from './line-codes.ts'

export interface PageSize {
  readonly width: number
  readonly left: number
  readonly right: number
}
const measure = (e: Element | undefined, name: string): number | undefined => {
  const length = lengthOf(attribute(e, name))
  return length === undefined ? undefined : twips(length)
}
export function pageSize(properties: Element | undefined): PageSize {
  const size = child(properties, 'w:pgSz'),
    margin = child(properties, 'w:pgMar')
  return {
    width: measure(size, 'w:w') ?? 12_240,
    left: measure(margin, 'w:left') ?? 1440,
    right: measure(margin, 'w:right') ?? 1440,
  }
}
export function columnRoom(properties: Element | undefined): number {
  const { width, left, right } = pageSize(properties),
    columns = child(properties, 'w:cols'),
    count = Math.max(1, wholeOf(attribute(columns, 'w:num')) ?? 1),
    gap = measure(columns, 'w:space') ?? 720
  return Math.max(36, (width - left - right - gap * (count - 1)) / count / 20)
}
const formatNumber = (name: string | undefined): number | undefined =>
  numberFormats.find(([, one]) => one === name)?.[0]
const sideNames = { 'w:top': 'top', 'w:left': 'left', 'w:bottom': 'bottom', 'w:right': 'right' } as const
export function sectionCodes(properties: Element | undefined, theme: Theme): Codes {
  const size = child(properties, 'w:pgSz'),
    margin = child(properties, 'w:pgMar'),
    page = pageSize(properties),
    columns = child(properties, 'w:cols'),
    each = childrenOf(columns, 'w:col'),
    count = Math.max(1, Math.min(45, wholeOf(attribute(columns, 'w:num')) ?? 1)),
    isUneven = attribute(columns, 'w:equalWidth') !== undefined && !isOn(attribute(columns, 'w:equalWidth')),
    numbers = child(properties, 'w:pgNumType'),
    first = wholeOf(attribute(numbers, 'w:start')),
    format = formatNumber(attribute(numbers, 'w:fmt')),
    start = sectionStarts.findIndex((name) => name === valueOf(properties, 'w:type')),
    vertical = verticals.findIndex((name) => name === valueOf(properties, 'w:vAlign')),
    borders = readBorders(theme, child(properties, 'w:pgBorders')),
    counting = child(properties, 'w:lnNumType')
  return [
    ...code(section.starts, start < 0 ? 2 : start),
    ...(switchOf(properties, 'w:titlePg') === true ? code(section.title, 1) : []),
    ...(attribute(size, 'w:orient') === 'landscape' ? code(section.landscape, 2) : []),
    ...codeWord(section.width, page.width),
    ...codeWord(section.height, measure(size, 'w:h') ?? 15_840),
    ...codeWord(section.left, page.left),
    ...codeWord(section.right, page.right),
    ...codeWord(section.top, measure(margin, 'w:top') ?? 1440),
    ...codeWord(section.bottom, measure(margin, 'w:bottom') ?? 1440),
    ...codeWord(section.gutter, measure(margin, 'w:gutter') ?? 0),
    ...codeWord(section.header, measure(margin, 'w:header') ?? 720),
    ...codeWord(section.footer, measure(margin, 'w:footer') ?? 720),
    ...(format === undefined ? [] : code(section.numbers, format)),
    ...(first === undefined
      ? []
      : [...code(section.restart, 1), ...codeWord(section.first, first), ...code(section.newFirst, ...four(first))]),
    ...(count === 1
      ? []
      : [
          ...codeWord(section.columns, count - 1),
          ...codeWord(section.columnGap, measure(columns, 'w:space') ?? 720),
          ...(isUneven
            ? [
                ...code(section.evenColumns, 0),
                ...each
                  .slice(0, count)
                  .flatMap((one, i) => [
                    ...two(section.columnWidth),
                    i,
                    ...two(measure(one, 'w:w') ?? 720),
                    ...(i === count - 1 ? [] : [...two(section.columnSpace), i, ...two(measure(one, 'w:space') ?? 0)]),
                  ]),
              ]
            : []),
          ...(attribute(columns, 'w:sep') !== undefined && isOn(attribute(columns, 'w:sep'))
            ? code(section.lineBetween, 1)
            : []),
        ]),
    ...(vertical > 0 ? code(section.vertical, vertical) : []),
    ...(switchOf(properties, 'w:bidi') === true ? code(section.rightToLeft, 1) : []),
    ...(counting === undefined
      ? []
      : [
          ...codeWord(section.lineEvery, wholeOf(attribute(counting, 'w:countBy')) ?? 1),
          ...codeWord(section.lineGap, measure(counting, 'w:distance') ?? 0),
          ...codeWord(section.lineFirst, wholeOf(attribute(counting, 'w:start')) ?? 0),
          ...code(
            section.lineRestart,
            Math.max(0, ['newPage', 'newSection', 'continuous'].indexOf(attribute(counting, 'w:restart') ?? 'newPage')),
          ),
        ]),
    ...sectionBorders.flatMap(([name, old, now]) => {
      const line = borders[sideNames[name]]
      return line === undefined ? [] : [...code(old, ...oldLine(line)), ...code(now, ...newLine(line))]
    }),
  ]
}
