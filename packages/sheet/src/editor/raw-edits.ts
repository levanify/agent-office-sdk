import type { FormattingStep } from '../changing/formatting-recipe.ts'
import type { RangeMapping } from '../changing/outside-books.ts'
import type { DuplicateKeys, PersonId, RawEdit, SplitFields } from '@office/core'
import type { chartKindNames } from '@office/draw/editor'
import type { Typed } from '../changing/typed-text.ts'

export type Written = Typed['value'] | { readonly kind: 'skip' }
export type StyleChange = Readonly<Record<string, unknown>>
export type CopiedPart = 'everything' | 'values' | 'formulas' | 'formats'
export interface PasteHow {
  readonly what?: CopiedPart
  readonly swap?: boolean
  readonly skipBlanks?: boolean
  readonly visibleOnly?: boolean
  readonly combine?: 'add' | 'subtract' | 'multiply' | 'divide'
}
export const setCells = (at: string, values: readonly (readonly Written[])[], validate = false): RawEdit => ({
  edit: 'setCells',
  at,
  values,
  ...(validate ? { validate } : {}),
})
export const clearCells = (range: string, what: 'content' | 'spaces' | 'formats' | 'everything'): RawEdit => ({
  edit: 'clearCells',
  range,
  what,
})
export const copyCells = (from: string, to: string, how: PasteHow = {}, validate = false): RawEdit => ({
  edit: 'copyCells',
  from,
  to,
  ...how,
  ...(validate ? { validate } : {}),
})
export const moveCells = (from: string, to: string): RawEdit => ({ edit: 'moveCells', from, to })
export const fillCells = (
  range: string,
  direction: 'down' | 'up' | 'right' | 'left',
  mode: 'copy' | 'series',
  from: number,
): RawEdit => ({ edit: 'fillCells', range, direction, mode, from })
export const setReferences = (range: string, fixed: 'all' | 'none' | 'row' | 'column'): RawEdit => ({
  edit: 'setReferences',
  range,
  fixed,
})
export const moveAxes = (range: string, before: string): RawEdit => ({ edit: 'moveAxes', range, before })
export const setTextStyle = (at: string, from: number, to: number, font: StyleChange | null): RawEdit => ({
  edit: 'setTextStyle',
  at,
  from,
  to,
  font,
})
export const recordOperations = (steps: readonly FormattingStep[], target: string): RawEdit => ({
  edit: 'recordOperations',
  action: 'replay',
  steps,
  parameters: { target },
})
export const setStyle = (range: string, style: StyleChange): RawEdit => ({ edit: 'setStyle', range, ...style })
export const mergeCells = (range: string, how: 'merge' | 'across' | 'split', contentMayGo = false): RawEdit => ({
  edit: 'mergeCells',
  range,
  how,
  ...(contentMayGo ? { contentMayGo } : {}),
})
export const insertRows = (before: string, count: number): RawEdit => ({ edit: 'insertRows', before, count })
export const insertColumns = (before: string, count: number): RawEdit => ({ edit: 'insertColumns', before, count })
export const deleteRows = (rows: readonly string[]): RawEdit => ({ edit: 'deleteRows', rows })
export const deleteColumns = (columns: readonly string[]): RawEdit => ({ edit: 'deleteColumns', columns })
export const insertCells = (range: string, shift: 'down' | 'right'): RawEdit => ({ edit: 'insertCells', range, shift })
export const deleteCells = (range: string, shift: 'up' | 'left'): RawEdit => ({ edit: 'deleteCells', range, shift })
export type LineKind = 'rows' | 'columns'
export const setSize = (of: LineKind, lines: string, size: number | 'fit'): RawEdit => ({
  edit: 'setSize',
  [of]: lines,
  size,
})
export const setHidden = (of: LineKind, lines: string, hidden: boolean): RawEdit => ({
  edit: 'setHidden',
  [of]: lines,
  hidden,
})
export const setGroup = (
  of: LineKind,
  lines: string,
  change: { readonly level: number } | { readonly closed: boolean },
): RawEdit => ({ edit: 'setGroup', [of]: lines, ...change })
export const addSheet = (name: string, position: number): RawEdit => ({ edit: 'addSheet', name, position })
export const renameSheet = (sheet: string, name: string): RawEdit => ({ edit: 'renameSheet', sheet, name })
export const moveSheet = (sheet: string, position: number): RawEdit => ({ edit: 'moveSheet', sheet, position })
export const copySheet = (sheet: string, name: string, position: number): RawEdit => ({
  edit: 'copySheet',
  sheet,
  name,
  position,
})
export const deleteSheet = (sheet: string): RawEdit => ({ edit: 'deleteSheet', sheet })
export const setSheetView = (sheet: string, view: StyleChange): RawEdit => ({ edit: 'setSheetView', sheet, ...view })
export const setName = (name: string, means: string, more: StyleChange = {}): RawEdit => ({
  edit: 'setName',
  name,
  means,
  ...more,
})
export const deleteName = (name: string, more: StyleChange = {}): RawEdit => ({ edit: 'deleteName', name, ...more })
export interface SortBy {
  readonly column: string
  readonly descending: boolean
  readonly fill?: string
  readonly font?: string
}
export const removeDuplicates = (rows: string, duplicates: DuplicateKeys): RawEdit => ({
  edit: 'deleteRows',
  rows,
  duplicates,
})
export const splitText = (range: string, options: SplitFields, overwrite: boolean): RawEdit => ({
  edit: 'splitText',
  range,
  ...options,
  overwrite,
})
export const sort = (range: string, by: readonly SortBy[], headings: boolean): RawEdit => ({
  edit: 'sort',
  range,
  by,
  headings,
})
export interface FilterAsk {
  readonly column: string
  readonly font?: string
  readonly fill?: string
  readonly values?: readonly string[] | undefined
  readonly blanks?: boolean | undefined
  readonly conditions?: readonly { readonly is: string; readonly value: string }[] | undefined
  readonly both?: boolean | undefined
  readonly top?: number | undefined
}
export const setFilter = (range: string, columns: readonly FilterAsk[] | null): RawEdit => ({
  edit: 'setFilter',
  range,
  columns,
})
export const setHyperlink = (at: string, to: StyleChange | null): RawEdit => ({
  edit: 'setHyperlink',
  at,
  ...(to ?? { to: null }),
})
export const setNote = (cell: string, text: string | null): RawEdit => ({ edit: 'setNote', cell, text })
export const addComment = (at: string, text: string): RawEdit => ({ edit: 'addComment', at, text })
export const setPageSetup = (sheet: string, setup: StyleChange): RawEdit => ({ edit: 'setPageSetup', sheet, ...setup })
export const recalculate = (random: boolean): RawEdit => ({ edit: 'recalculate', random })
export const confirmResults = (range: string): RawEdit => ({ edit: 'confirmResults', range, oldIsFine: true })
export const replyToComment = (comment: string, text: string): RawEdit => ({ edit: 'replyToComment', comment, text })
export const resolveComment = (comment: string, open: boolean): RawEdit => ({ edit: 'resolveComment', comment, open })
export const deleteComment = (comment: string): RawEdit => ({ edit: 'deleteComment', comment })
type To = StyleChange
export const editComment = (comment: string, text: string): RawEdit => ({ edit: 'editComment', comment, text })
export const goalSeek = (
  result: string,
  wanted: number,
  input: string,
  limits: { readonly from?: number; readonly to?: number; readonly close?: number; readonly tries?: number } = {},
): RawEdit => ({ edit: 'goalSeek', result, wanted, input, ...limits })
export const setConditionalFormats = (to: To): RawEdit => ({ edit: 'setConditionalFormats', ...to })
export const setInputRule = (to: To): RawEdit => ({ edit: 'setInputRule', ...to })
export const setArrayFormula = (to: To): RawEdit => ({ edit: 'setArrayFormula', ...to })
export const setSensitivityTable = (to: To): RawEdit => ({ edit: 'setSensitivityTable', ...to })
export const setCellWatch = (cell: string, watched: boolean): RawEdit => ({ edit: 'setCellWatch', cell, watched })
export const setScenario = (to: To): RawEdit => ({ edit: 'setScenario', ...to })
export const setPivot = (to: To): RawEdit => ({ edit: 'setPivot', ...to })
export const setTable = (to: To): RawEdit => ({ edit: 'setTable', ...to })
export const removeTable = (table: string): RawEdit => ({ edit: 'removeTable', table })
export const protectWorkbook = (on: boolean, allowed: readonly string[]): RawEdit => ({
  edit: 'protectWorkbook',
  on,
  allowed,
})
export const rangePolicy = (range: string, grants: readonly PersonId[] | null): RawEdit => ({
  edit: 'rangePolicy',
  range,
  grants,
})
export const protectSheet = (sheet: string, to: To): RawEdit => ({ edit: 'protectSheet', sheet, ...to })
export const setCalculation = (to: To): RawEdit => ({ edit: 'setCalculation', ...to })
export const setOutsideLinks = (
  workbook: string,
  become: 'values' | { readonly artifact: string; readonly rangeMap?: readonly RangeMapping[] },
): RawEdit => ({ edit: 'setOutsideLinks', workbook, become })
export const replaceText = (to: To): RawEdit => ({ edit: 'replaceText', ...to })
export const linkTo = (at: string, artifact: string, address: string): RawEdit => ({
  edit: 'linkTo',
  at,
  artifact,
  address,
})
export const updateLinks = (links: 'all' | readonly string[]): RawEdit => ({ edit: 'updateLinks', links })
export const removeLink = (at: string): RawEdit => ({ edit: 'removeLink', at, oldIsFine: true })
export const citeSource = (at: string, to: To): RawEdit => ({ edit: 'citeSource', at, ...to })
export const removeSource = (at: string): RawEdit => ({ edit: 'removeSource', at })
export const deleteShapes = (sheet: string, shapes: readonly string[]): RawEdit => ({
  edit: 'deleteShapes',
  sheet,
  shapes,
})
export const addShape = (
  input:
    | { readonly at: string; readonly kind: 'rect' | 'roundRect' | 'ellipse' | 'diamond' }
    | { readonly from: string; readonly to: string; readonly kind: 'connector' },
): RawEdit => ({ edit: 'addShape', ...input })
export const addPicture = (
  target: { readonly at: string } | { readonly replace: string },
  upload: string,
  description: string,
  inCell = false,
): RawEdit => ({ edit: 'addPicture', ...target, upload, description, ...(inCell ? { inCell } : {}) })
export const placeOnSheet = (shape: string, to: To): RawEdit => ({ edit: 'placeOnSheet', shape, ...to })
export const copyChart = (chart: string, to: string): RawEdit => ({ edit: 'copyChart', chart, to })
export type ChartKindName = keyof typeof chartKindNames
export const moveChartToSheet = (chart: string, name: string, position?: number): RawEdit => ({
  edit: 'moveChartToSheet',
  chart,
  name,
  ...(position === undefined ? {} : { position }),
})
export const addChart = (
  on: string,
  kind: ChartKindName,
  data: unknown,
  title: string,
  snapshotBins?: number | readonly number[],
): RawEdit => ({
  edit: 'addChart',
  on,
  kind,
  data,
  ...(snapshotBins === undefined ? {} : { snapshotBins }),
  ...(title === '' ? {} : { title }),
})
export interface SparkChoices {
  readonly kind: 'line' | 'column' | 'winLoss'
  readonly empty: 'gap' | 'zero' | 'span'
  readonly markers: boolean
  readonly shared: boolean
  readonly colour: string
  readonly axis: boolean
}
export const setSparkline = (target: string, source: string | null, options: SparkChoices): RawEdit => ({
  edit: 'setSparkline',
  target,
  source,
  ...options,
})
