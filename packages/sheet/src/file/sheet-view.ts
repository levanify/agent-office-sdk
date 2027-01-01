import { ownData } from '@office/core'
import {
  attribute,
  child,
  element,
  flagAt,
  numberAt,
  withAttributes,
  withChild,
  withChildren,
  without,
  type Element,
} from '@office/ooxml'
import { columnLetters, readSpot } from '../model/address.ts'
import { View as ViewPart } from '../model/sheet-parts.ts'
import { readColour, writeColour } from './colours.ts'
import { fitsOnPages } from './page-setup.ts'
import type { View } from './places.ts'
import { given, type SheetSource } from './sheet-source.ts'
import { fileWidth, shownOfPixels, shownWidth } from '../model/column-width.ts'
const readViewPart = ownData(ViewPart)

export function readView(source: SheetSource): ViewPart {
  const view = child(source.one('sheetViews'), 'sheetView'),
    pane = child(view, 'pane'),
    outline = child(source.one('sheetPr'), 'outlinePr'),
    frozen = (attribute(pane, 'state') ?? '').startsWith('frozen')
  return readViewPart({
    ...(flagAt(outline, 'summaryBelow') === false ? { summaryAbove: true } : {}),
    ...(flagAt(outline, 'summaryRight') === false ? { summaryLeft: true } : {}),
    frozenRows: frozen ? (numberAt(pane, 'ySplit') ?? 0) : 0,
    frozenColumns: frozen ? (numberAt(pane, 'xSplit') ?? 0) : 0,
    gridLines: flagAt(view, 'showGridLines') ?? true,
    headings: flagAt(view, 'showRowColHeaders') ?? true,
    zeros: flagAt(view, 'showZeros') ?? true,
    formulas: flagAt(view, 'showFormulas') ?? false,
    zoom: numberAt(view, 'zoomScale') ?? 100,
    fromRight: flagAt(view, 'rightToLeft') ?? false,
    ...given('tabColour', readColour(child(source.one('sheetPr'), 'tabColor'))),
  })
}
const order = ['pane', 'selection', 'pivotSelection', 'extLst'] as const,
  off = (flag: boolean): false | undefined => (flag ? undefined : false),
  on = (flag: boolean): true | undefined => (flag ? true : undefined)

function visible<Key>(
  axis: { readonly length: number; readonly keyAt: (position: number) => Key | undefined },
  sizes: ReadonlyMap<Key, { readonly hidden: boolean }>,
  from: number,
): number {
  const start = Math.min(from, axis.length)
  for (let at = start; at <= axis.length; at++) {
    const key = axis.keyAt(at)
    if (key === undefined || sizes.get(key)?.hidden !== true) return at
  }
  return start
}
const topLeft = (views: Element | undefined): string | undefined =>
  attribute(child(child(views, 'sheetView'), 'pane'), 'topLeftCell')
export function paneOrigin(
  now: View,
  before: View,
  source: Element | undefined,
  shifted: Element | undefined,
): string | undefined {
  const { frozenRows, frozenColumns } = now.sheet.parts.view,
    was = before.sheet.parts.view,
    origin = visibleOrigin(now, before, source, shifted)
  const settled =
    source === shifted &&
    frozenRows === was.frozenRows &&
    frozenColumns === was.frozenColumns &&
    origin === visibleOrigin(before, before, source, source)
  return settled ? topLeft(source) : origin
}
function visibleOrigin(
  { sheet }: View,
  before: View,
  source: Element | undefined,
  shifted: Element | undefined,
): string | undefined {
  const { frozenRows, frozenColumns } = sheet.parts.view
  if (frozenRows === 0 && frozenColumns === 0) return undefined
  const prior = before.sheet,
    rows = prior.parts.view.frozenRows,
    columns = prior.parts.view.frozenColumns
  const start = topLeft(source),
    now = topLeft(shifted)
  const original = start === undefined ? undefined : readSpot(start)?.box,
    current = now === undefined ? undefined : readSpot(now)?.box
  const scrolled = original !== undefined && current !== undefined && (rows > 0 || columns > 0)
  const fromRow = scrolled && original.fromRow > visible(prior.rows, prior.rowSizes, rows + 1) ? current.fromRow : 1
  const fromColumn =
    scrolled && original.fromColumn > visible(prior.columns, prior.columnSizes, columns + 1) ? current.fromColumn : 1
  const row = visible(sheet.rows, sheet.rowSizes, Math.max(frozenRows + 1, fromRow))
  const column = visible(sheet.columns, sheet.columnSizes, Math.max(frozenColumns + 1, fromColumn))
  return columnLetters(column) + row
}
export function paneMoved(shifted: Element | undefined, origin: string | undefined): boolean {
  return origin !== undefined && topLeft(shifted) !== origin
}
export function writeSheetViews(
  { sheet }: View,
  old: Element | undefined,
  origin: string | undefined,
): readonly Element[] {
  const now = sheet.parts.view,
    all = old ?? element('sheetViews', {}, [element('sheetView', { workbookViewId: 0 })]),
    first = child(all, 'sheetView') ?? element('sheetView', { workbookViewId: 0 })
  const base = withAttributes(first, {
    showGridLines: off(now.gridLines),
    showRowColHeaders: off(now.headings),
    showZeros: off(now.zeros),
    showFormulas: on(now.formulas),
    zoomScale: now.zoom === 100 ? undefined : now.zoom,
    zoomScaleNormal: now.zoom === 100 ? undefined : now.zoom,
    rightToLeft: on(now.fromRight),
  })
  const pane = child(first, 'pane'),
    frozen = (attribute(pane, 'state') ?? '').startsWith('frozen'),
    same =
      now.frozenRows === (frozen ? (numberAt(pane, 'ySplit') ?? 0) : 0) &&
      now.frozenColumns === (frozen ? (numberAt(pane, 'xSplit') ?? 0) : 0)
  const next = same
    ? pane === undefined || origin === undefined
      ? base
      : withChild(base, withAttributes(pane, { topLeftCell: origin }), order)
    : withPane(without(base, 'pane', 'selection', 'pivotSelection'), now.frozenRows, now.frozenColumns, origin)
  return [
    withChildren(
      all,
      all.children.map((c) => (c === first ? next : c)),
    ),
  ]
}
function withPane(view: Element, rows: number, columns: number, origin: string | undefined): Element {
  const { topLeftCell: _scrolled, ...attributes } = view.attributes,
    plain = { ...view, attributes }
  if (rows === 0 && columns === 0) return plain
  const activePane = rows > 0 && columns > 0 ? 'bottomRight' : rows > 0 ? 'bottomLeft' : 'topRight'
  const pane = element('pane', {
    xSplit: columns > 0 ? columns : undefined,
    ySplit: rows > 0 ? rows : undefined,
    topLeftCell: origin,
    activePane,
    state: 'frozen',
  })
  const panes = rows > 0 && columns > 0 ? ['topRight', 'bottomLeft', 'bottomRight'] : [activePane]
  return withChild(
    withChildren(plain, [...panes.map((p) => element('selection', { pane: p })), ...plain.children]),
    pane,
    order,
  )
}

export function writeSheetProperties({ sheet }: View, old: Element | undefined): readonly Element[] {
  const names = ['tabColor', 'outlinePr', 'pageSetUpPr'],
    { tabColour, summaryAbove, summaryLeft } = sheet.parts.view,
    fits = fitsOnPages(sheet.parts.page),
    was = without(old ?? element('sheetPr'), 'tabColor'),
    base =
      (flagAt(was, 'transitionEvaluation') === true) === (sheet.parts.oldFormulaRules === true)
        ? was
        : withAttributes(was, { transitionEvaluation: on(sheet.parts.oldFormulaRules === true) })
  const outlined =
    summaryAbove === true || summaryLeft === true
      ? withChild(
          base,
          withAttributes(child(base, 'outlinePr') ?? element('outlinePr'), {
            summaryBelow: summaryAbove === true ? false : undefined,
            summaryRight: summaryLeft === true ? false : undefined,
          }),
          names,
        )
      : base
  const coloured = tabColour === undefined ? outlined : withChild(outlined, writeColour('tabColor', tabColour), names)
  const setup = withAttributes(child(coloured, 'pageSetUpPr') ?? element('pageSetUpPr'), { fitToPage: on(fits) })
  const next =
    Object.keys(setup.attributes).length === 0 ? without(coloured, 'pageSetUpPr') : withChild(coloured, setup, names)
  return next.children.length === 0 && Object.keys(next.attributes).length === 0 ? [] : [next]
}

const edge = 5
export const usesOldRules = (source: SheetSource): true | undefined =>
  flagAt(source.one('sheetPr'), 'transitionEvaluation') === true ? true : undefined
export function readSizes(
  source: SheetSource,
  pixels: number,
): { readonly standardWidth: number; readonly standardHeight: number } {
  const e = source.one('sheetFormatPr'),
    width = numberAt(e, 'defaultColWidth'),
    chars = numberAt(e, 'baseColWidth') ?? 8
  const usual = Math.ceil((chars * pixels + edge) / 8) * 8
  return {
    standardWidth: width === undefined ? shownOfPixels(usual, pixels) : shownWidth(width),
    standardHeight: numberAt(e, 'defaultRowHeight') ?? 15,
  }
}
export function outlineLevels({ sheet }: View): { readonly rows: number; readonly columns: number } {
  let rows = 0,
    columns = 0
  for (const size of sheet.rowSizes.values()) rows = Math.max(rows, size.level)
  for (const size of sheet.columnSizes.values()) columns = Math.max(columns, size.level)
  return { rows, columns }
}
export function writeSheetFormat(view: View, old: Element | undefined, before: View): readonly Element[] {
  const { standardWidth, standardHeight } = view.sheet.parts,
    levels = outlineLevels(view),
    was = before.sheet.parts
  return [
    withAttributes(old ?? element('sheetFormatPr', { defaultRowHeight: standardHeight }), {
      ...(old !== undefined && standardWidth === was.standardWidth
        ? {}
        : { defaultColWidth: Math.abs(standardWidth - 8.43) < 0.005 ? undefined : fileWidth(standardWidth) }),
      ...(standardHeight === was.standardHeight ? {} : { defaultRowHeight: standardHeight, customHeight: true }),
      outlineLevelRow: levels.rows === 0 ? undefined : levels.rows,
      outlineLevelCol: levels.columns === 0 ? undefined : levels.columns,
    }),
  ]
}
