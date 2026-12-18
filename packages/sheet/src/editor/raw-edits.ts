import type { RawEdit } from '@office/core'
import type { Typed } from './typed-text.ts'

export type Written = Typed['value'] | { readonly kind: 'skip' }
export type StyleChange = Readonly<Record<string, unknown>>
export type CopiedPart = 'everything' | 'values' | 'formulas' | 'formats'
export interface PasteHow { readonly what?: CopiedPart; readonly swap?: boolean; readonly skipBlanks?: boolean; readonly visibleOnly?: boolean; readonly combine?: 'add' | 'subtract' | 'multiply' | 'divide' }
export const setCells = (at: string, values: readonly (readonly Written[])[]): RawEdit => ({ edit: 'setCells', at, values })
export const clearCells = (range: string, what: 'content' | 'formats' | 'everything'): RawEdit => ({ edit: 'clearCells', range, what })
export const copyCells = (from: string, to: string, how: PasteHow = {}): RawEdit => ({ edit: 'copyCells', from, to, ...how })
export const moveCells = (from: string, to: string): RawEdit => ({ edit: 'moveCells', from, to })
export const fillCells = (range: string, direction: 'down' | 'up' | 'right' | 'left', mode: 'copy' | 'series', from: number): RawEdit => ({ edit: 'fillCells', range, direction, mode, from })
export const setReferences = (range: string, fixed: 'all' | 'none' | 'row' | 'column'): RawEdit => ({ edit: 'setReferences', range, fixed })
export const setStyle = (range: string, style: StyleChange): RawEdit => ({ edit: 'setStyle', range, ...style })
export const mergeCells = (range: string, merge: boolean): RawEdit => ({ edit: 'mergeCells', range, how: merge ? 'merge' : 'split' })
export const insertRows = (before: string, count: number): RawEdit => ({ edit: 'insertRows', before, count })
export const insertColumns = (before: string, count: number): RawEdit => ({ edit: 'insertColumns', before, count })
export const deleteRows = (rows: readonly string[]): RawEdit => ({ edit: 'deleteRows', rows })
export const deleteColumns = (columns: readonly string[]): RawEdit => ({ edit: 'deleteColumns', columns })
export const insertCells = (range: string, shift: 'down' | 'right'): RawEdit => ({ edit: 'insertCells', range, shift })
export const deleteCells = (range: string, shift: 'up' | 'left'): RawEdit => ({ edit: 'deleteCells', range, shift })
export type LineKind = 'rows' | 'columns'
export const setSize = (of: LineKind, lines: string, size: number | 'fit'): RawEdit => ({ edit: 'setSize', [of]: lines, size })
export const setHidden = (of: LineKind, lines: string, hidden: boolean): RawEdit => ({ edit: 'setHidden', [of]: lines, hidden })
export const setGroup = (of: LineKind, lines: string, change: { readonly level: number } | { readonly closed: boolean }): RawEdit => ({ edit: 'setGroup', [of]: lines, ...change })
export const addSheet = (name: string, position: number): RawEdit => ({ edit: 'addSheet', name, position })
export const renameSheet = (sheet: string, name: string): RawEdit => ({ edit: 'renameSheet', sheet, name })
export const moveSheet = (sheet: string, position: number): RawEdit => ({ edit: 'moveSheet', sheet, position })
export const copySheet = (sheet: string, name: string, position: number): RawEdit => ({ edit: 'copySheet', sheet, name, position })
export const deleteSheet = (sheet: string): RawEdit => ({ edit: 'deleteSheet', sheet })
export const setSheetView = (sheet: string, view: StyleChange): RawEdit => ({ edit: 'setSheetView', sheet, ...view })
export const setName = (name: string, means: string, more: StyleChange = {}): RawEdit => ({ edit: 'setName', name, means, ...more })
export const deleteName = (name: string, more: StyleChange = {}): RawEdit => ({ edit: 'deleteName', name, ...more })
export interface SortBy { readonly column: string; readonly descending: boolean }
export const sort = (range: string, by: readonly SortBy[], headings: boolean): RawEdit => ({ edit: 'sort', range, by, headings })
export interface FilterAsk { readonly column: string; readonly values?: readonly string[] | undefined; readonly blanks?: boolean | undefined; readonly conditions?: readonly { readonly is: string; readonly value: string }[] | undefined; readonly both?: boolean | undefined; readonly top?: number | undefined }
export const setFilter = (range: string, columns: readonly FilterAsk[] | null): RawEdit => ({ edit: 'setFilter', range, columns })
export const setHyperlink = (at: string, to: { readonly to: string } | { readonly place: string } | null): RawEdit => ({ edit: 'setHyperlink', at, ...(to ?? { to: null }) })
export const setNote = (cell: string, text: string | null): RawEdit => ({ edit: 'setNote', cell, text })
export const addComment = (at: string, text: string): RawEdit => ({ edit: 'addComment', at, text })
export const setPageSetup = (sheet: string, setup: StyleChange): RawEdit => ({ edit: 'setPageSetup', sheet, ...setup })
export const recalculate = (): RawEdit => ({ edit: 'recalculate' })
export const replyToComment = (comment: string, text: string): RawEdit => ({ edit: 'replyToComment', comment, text })
export const resolveComment = (comment: string, open: boolean): RawEdit => ({ edit: 'resolveComment', comment, open })
export const deleteComment = (comment: string): RawEdit => ({ edit: 'deleteComment', comment })
export const goalSeek = (cell: string, value: number, input: string): RawEdit => ({ edit: 'goalSeek', cell, value, input })
export const chartKindNames = [
  { value: 'column', says: 'Columns' }, { value: 'stacked_column', says: 'Stacked columns' }, { value: 'percent_column', says: 'Columns to 100%' }, { value: 'bar', says: 'Bars' }, { value: 'stacked_bar', says: 'Stacked bars' }, { value: 'line', says: 'Lines' }, { value: 'area', says: 'Area' }, { value: 'stacked_area', says: 'Stacked area' },
  { value: 'pie', says: 'Pie' }, { value: 'doughnut', says: 'Doughnut' }, { value: 'combo', says: 'Columns and a line' }, { value: 'bridge', says: 'Bridge' }, { value: 'football_field', says: 'Football field' }, { value: 'stacked_with_totals', says: 'Stacked columns with totals' }, { value: 'growth_line', says: 'Columns with growth' },
] as const
export type ChartKindName = (typeof chartKindNames)[number]['value']
export const addChart = (on: string, kind: ChartKindName, data: { readonly range: string; readonly seriesIn: 'rows' | 'columns' }, title: string): RawEdit => ({ edit: 'addChart', on, kind, data, ...(title === '' ? {} : { title }) })
