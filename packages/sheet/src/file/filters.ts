import type { RuleLook } from './read-styles.ts'
import type { RuleLooks } from './format-rules.ts'
import { KeptXml } from '@office/core'
import {
  attribute,
  childrenOf,
  element,
  elementsOf,
  flagAt,
  numberAt,
  readXml,
  withAttributes,
  writeXml,
  type Element,
} from '@office/ooxml'
import { filtersOn, hides } from '../calculator/filtered-rows.ts'
import { columnKey } from '../model/ids.ts'
import { Filter } from '../model/sheet-parts.ts'
import type { Sheet, WorkbookReader } from '../model/workbook.ts'
import { readEscaped, writeEscaped } from './escaped-text.ts'
import { areaIn, boxIn, refOf, type View } from './places.ts'
import { given, extensions, extensionIn } from './sheet-source.ts'
import { treesNamed, type Sliced } from './xml-slices.ts'
import type { SheetReader } from '../model/workbook.ts'

export function readFilter(e: Element | undefined, styles: readonly RuleLook[]): Filter | undefined {
  const area = areaIn(attribute(e, 'ref'))
  if (e === undefined || area === undefined) return undefined
  const columns = childrenOf(e, 'filterColumn').map((f) => {
    const list = childrenOf(f, 'filters')[0],
      custom = childrenOf(f, 'customFilters')[0],
      top = childrenOf(f, 'top10')[0]
    const color = childrenOf(f, 'colorFilter')[0],
      which = numberAt(color, 'dxfId'),
      style = which === undefined ? undefined : styles[which]
    const font = flagAt(color, 'cellColor') === false,
      ink = font ? style?.fontColour : style?.fill?.colour
    const shade = ink !== undefined && 'rgb' in ink ? (font ? { font: ink.rgb } : { fill: ink.rgb }) : {}
    const conditions =
      custom === undefined
        ? undefined
        : childrenOf(custom, 'customFilter').map((c) => ({
            compare: attribute(c, 'operator') ?? 'equal',
            value: readEscaped(attribute(c, 'val') ?? ''),
          }))
    return {
      ...shade,
      column: columnKey(area.fromColumn + (numberAt(f, 'colId') ?? 0)),
      ...given(
        'values',
        list === undefined ? undefined : childrenOf(list, 'filter').map((v) => readEscaped(attribute(v, 'val') ?? '')),
      ),
      ...given('blanks', flagAt(list, 'blank')),
      ...given('conditions', conditions),
      ...given('both', flagAt(custom, 'and')),
      ...given(
        'top',
        top === undefined || flagAt(top, 'percent') === true || flagAt(top, 'top') === false
          ? undefined
          : numberAt(top, 'val'),
      ),
      kept: KeptXml.parse(writeXml(f, false)),
    }
  })
  return Filter.parse({ area, columns, kept: KeptXml.parse(writeXml({ ...e, children: [] }, false)) })
}
type Column = Filter['columns'][number]
function writeColumn(column: Column, colId: number, looks: RuleLooks): Element {
  const base = column.kept === undefined ? element('filterColumn') : readXml(column.kept),
    was = elementsOf(base)
  const list = was.find((c) => c.name === 'filters'),
    custom = was.find((c) => c.name === 'customFilters'),
    top = was.find((c) => c.name === 'top10'),
    dates = childrenOf(list, 'dateGroupItem')
  const colour = column.fill ?? column.font
  if (colour !== undefined) {
    const original = childrenOf(base, 'colorFilter')[0],
      rgb = { rgb: colour }
    const style: RuleLook =
      column.fill !== undefined ? { fill: { pattern: 'solid', colour: rgb } } : { fontColour: rgb }
    const dxfId = looks.numberOf(style, numberAt(original, 'dxfId'))
    return {
      ...withAttributes(base, { colId }),
      children: [element('colorFilter', { dxfId, cellColor: column.fill !== undefined })],
    }
  }
  const inside =
    column.values !== undefined || column.blanks === true
      ? [
          element('filters', { ...list?.attributes, blank: column.blanks === true ? true : undefined }, [
            ...(column.values ?? []).map((v) => element('filter', { val: writeEscaped(v) })),
            ...dates,
          ]),
        ]
      : column.conditions !== undefined
        ? [
            element(
              'customFilters',
              { ...custom?.attributes, and: column.both === true ? true : undefined },
              column.conditions.map((c) =>
                element('customFilter', {
                  operator: c.compare === 'equal' ? undefined : c.compare,
                  val: writeEscaped(c.value),
                }),
              ),
            ),
          ]
        : column.top !== undefined
          ? [withAttributes(top ?? element('top10'), { val: column.top, filterVal: undefined })]
          : was.filter((c) => c !== list && c !== custom)
  return { ...withAttributes(base, { colId }), children: inside }
}
export const filterMeaning = (filter: Filter, { sheet }: View) => ({
  ...filter,
  area: refOf(sheet, filter.area),
  columns: filter.columns.map((c) => ({ ...c, column: sheet.columns.positionOf(c.column) })),
})
export function writeFilter(filter: Filter, { sheet }: View, looks: RuleLooks): Element | undefined {
  const box = boxIn(sheet, filter.area),
    ref = refOf(sheet, filter.area)
  if (box === undefined || ref === undefined) return undefined
  const columns = filter.columns
    .flatMap((c) => {
      const at = sheet.columns.positionOf(c.column)
      return at === undefined || at < box.fromColumn || at > box.toColumn
        ? []
        : [{ at: at - box.fromColumn, column: c }]
    })
    .sort((a, b) => a.at - b.at)
  return {
    ...withAttributes(filter.kept === undefined ? element('autoFilter') : readXml(filter.kept), { ref }),
    children: columns.map(({ at, column }) => writeColumn(column, at, looks)),
  }
}
export function manualPositions(sheet: SheetReader): string {
  return [...sheet.rowSizes]
    .flatMap(([row, size]) =>
      size.manual === true && size.filtered === true ? (sheet.rows.positionOf(row) ?? []) : [],
    )
    .sort((a, b) => a - b)
    .join(' ')
}
export function markFiltered(book: WorkbookReader, sheet: Sheet, sliced: Sliced | undefined): void {
  const hidden = [...sheet.rowSizes].filter(([, size]) => size.hidden),
    filters = hidden.length === 0 ? [] : filtersOn(sheet).map((filter) => hides(book, sheet, filter))
  if (filters.length === 0) return
  const source = sliced === undefined ? undefined : extensionIn(treesNamed(sliced, 'extLst')[0], extensions.manualRows)
  const manual = new Set(
    (source?.name === 'ao:manualRows' && source.attributes['xmlns:ao'] === extensions.manualRows
      ? (source.attributes['rows'] ?? '')
      : ''
    ).split(' '),
  )
  for (const [row, size] of hidden) {
    const at = sheet.rows.positionOf(row)
    if (at !== undefined && filters.some((hidesRow) => hidesRow(at)))
      sheet.putRowSize(row, { ...size, filtered: true, ...(manual.has(String(at)) ? { manual: true } : {}) })
  }
}
