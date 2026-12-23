import type { Mark } from '../model/watermark.ts'
import type { DrawingChange } from '../edits/pictures/drawing.ts'
import type { Option } from '../model/word-choices.ts'
import type { MathStyle } from '../model/equations.ts'
import type { DiagramChange } from '../edits/pictures/diagram.ts'
import type { Sample } from '../model/code-sample.ts'
import type { datePictures, instructions } from '../model/word-expressions.ts'
import type { SortLanguage } from '../model/index-marks.ts'
import type { RawEdit } from '@office/core'
import { setChartData } from '@office/draw/editor'

type Change = Readonly<Record<string, unknown>>
export interface Reach {
  readonly from: number
  readonly to: number
}
export type Beside = 'start' | 'end' | { readonly after: string } | { readonly before: string }
const said = (edit: string, fields: Change): RawEdit => ({
  edit,
  ...Object.fromEntries(Object.entries(fields).filter(([, value]) => value !== undefined)),
})

export const rename = (title: string): RawEdit => said('rename', { title })
export const equation = (
  at: string,
  expression: string | null,
  how: { readonly index?: number; readonly offset?: number; readonly mathStyle?: MathStyle },
): RawEdit => said('equation', { at, expression, ...how })
export const setText = (
  at: string,
  text: string | readonly Change[] | Sample,
  part?: Reach,
  tracked?: boolean,
): RawEdit => said('setText', { at, text, part, tracked })
export const setTextStyle = (at: string, style: Change, part?: Reach, named?: string, tracked?: boolean): RawEdit =>
  said('setTextStyle', { at, style, part, named, tracked })
export const setParagraphStyle = (
  at: readonly string[],
  how: { readonly named?: string; readonly clear?: boolean; readonly style?: Change },
): RawEdit => said('setParagraphStyle', { at, ...how })
export const replaceText = (
  find: string,
  replacement: string,
  how: { readonly in?: readonly string[]; readonly matchCase?: boolean; readonly wholeWords?: boolean },
): RawEdit => said('replaceText', { find, replacement, ...how })
export const setHyperlink = (at: string, to: string | null, part?: Reach): RawEdit =>
  said('setHyperlink', { at, to, part })
export const splitParagraph = (at: string, offset: number): RawEdit => said('splitParagraph', { at, offset })
export const joinParagraphs = (first: string, second: string): RawEdit => said('joinParagraphs', { first, second })
export const insertBlocks = (where: Beside, blocks: readonly Change[]): RawEdit =>
  said('insertBlocks', { where, blocks })
export const deleteBlocks = (blocks: readonly string[]): RawEdit => said('deleteBlocks', { blocks })
export const moveBlocks = (blocks: readonly string[], where: Beside): RawEdit => said('moveBlocks', { blocks, where })
export const setList = (
  paragraphs: readonly string[],
  how: {
    readonly list?: 'none' | 'bullet' | Change
    readonly level?: number
    readonly continues?: string
    readonly restartAt?: number
  },
): RawEdit => said('setList', { paragraphs, ...how })
export const setNamedStyle = (name: string, how: Change): RawEdit => said('setNamedStyle', { name, ...how })
export const addLiveTable = (
  where: Beside,
  source: { readonly artifact: string; readonly range: string; readonly sourceRevision: number },
): RawEdit => said('addTable', { where, source })
export const addTable = (where: Beside, rows: readonly (readonly string[])[], more: Change = {}): RawEdit =>
  said('addTable', { where, content: rows, ...more })
export const setTableCells = (
  table: string,
  cells: string,
  how: { readonly content?: readonly (readonly unknown[])[]; readonly style?: Change },
): RawEdit => said('setTableCells', { table, cells, ...how })
export const insertTableRows = (table: string, before: number, count = 1): RawEdit =>
  said('insertTableRows', { table, before, count })
export const insertTableColumns = (table: string, before: number, count = 1): RawEdit =>
  said('insertTableColumns', { table, before, count })
export const deleteTableRows = (table: string, rows: readonly number[]): RawEdit =>
  said('deleteTableRows', { table, rows })
export const deleteTableColumns = (table: string, columns: readonly number[]): RawEdit =>
  said('deleteTableColumns', { table, columns })
export const mergeTableCells = (table: string, cells: string, merge: boolean): RawEdit =>
  said('mergeTableCells', { table, cells, merge })
export const setTableLayout = (table: string, layout: Change): RawEdit => said('setTableLayout', { table, ...layout })
export const changeDiagram = (at: string, change: DiagramChange): RawEdit => said('diagram', { at, change })
export const addPicture = (
  where: Beside | { readonly in: string },
  picture: { readonly upload: string; readonly description: string; readonly width?: number; readonly align?: string },
): RawEdit => said('addPicture', { where, ...picture })
export const replacePicture = (picture: string, upload: string, description?: string): RawEdit =>
  said('replacePicture', { picture, upload, description })
export const addChart = (where: Beside, kind: string, data: unknown, title: string): RawEdit =>
  said('addChart', { where, kind, data, title: title === '' ? undefined : title })
export const chartFromCells = (chart: string, artifact: string, range: string, seriesIn: 'columns' | 'rows'): RawEdit =>
  setChartData(chart, { artifact, range, seriesIn })
export const copyChart = (chart: string, where: Beside): RawEdit => said('copyChart', { chart, where })
export const cropPicture = (picture: string, edges: Change): RawEdit => said('cropPicture', { picture, ...edges })
export const setPosition = (shapes: readonly string[], how: Change): RawEdit => said('setPosition', { shapes, ...how })
export const insertBreak = (where: Beside, kind: 'page' | 'column' | 'section', starts?: string): RawEdit =>
  said('insertBreak', { where, kind, starts })
export const setSection = (section: string, how: Change): RawEdit => said('setSection', { section, ...how })
export const setHeaderFooter = (
  section: string,
  kind: 'header' | 'footer',
  pages: 'all' | 'first' | 'even' | 'others',
  content: readonly Change[] | { readonly watermark: Mark } | 'previous' | null,
): RawEdit => said('setHeaderFooter', { section, kind, pages, content })
export const setPageNumbers = (
  section: string | undefined,
  how: { readonly look?: string; readonly start?: number | null },
): RawEdit => said('setPageNumbers', { section, ...how })
export const addFootnote = (at: string, offset: number, text: string): RawEdit =>
  said('addFootnote', { at, offset, text })
export const control = (at: string, selected: string | null, options?: readonly Option[], status?: boolean): RawEdit =>
  said('control', { at, selected, options, status })
export const form = (fields?: readonly { readonly at: string; readonly binding: string }[]): RawEdit =>
  said('form', fields === undefined ? { lockMode: 'none' } : { lockMode: 'forms', fields })
export const bookmark = (
  name: string,
  change: { readonly at: string; readonly part?: Reach } | { readonly rename: string | null },
): RawEdit => said('bookmark', { name, ...change })
export const endnote = (at: string, text: string | null, offset?: number): RawEdit =>
  said('endnote', { at, text, ...(offset === undefined ? {} : { offset }) })
export const setFootnote = (footnote: string, text: string | null): RawEdit => said('setFootnote', { footnote, text })
export const buildingBlock = (input: {
  readonly library: string
  readonly blocks?: readonly string[]
  readonly where?: { readonly after: string }
  readonly parameters?: Readonly<Record<string, string>>
  readonly replace?: true
  readonly remove?: true
}): RawEdit => said('buildingBlock', input)
export const populate = (input: { readonly values: Readonly<Record<string, string | number | null>> }): RawEdit =>
  said('populate', input)
export const updateWordFields = (input: {
  readonly at?: string
  readonly instructions?: readonly (typeof instructions)[number][]
  readonly updatePolicy?: 'supported' | 'requireAll'
  readonly insertDate?: (typeof datePictures)[number]
}): RawEdit => said('updateWordFields', input)
export const setSubjectIndex = (input: {
  readonly at?: string
  readonly levels?: readonly string[]
  readonly collation?: SortLanguage
  readonly remove?: true
}): RawEdit => said('setSubjectIndex', input)
export const setBibliographySource = (source: Change): RawEdit => said('setBibliographySource', source)
export const addCaption = (at: string, text: string, label?: string, place?: 'above' | 'below'): RawEdit =>
  said('addCaption', { at, text, label, place })
export const addReference = (at: string, offset: number, to: string, show: string): RawEdit =>
  said('addReference', { at, offset, to, show })
export const insertContents = (where: Beside, from: number, to: number, title: string, label?: string): RawEdit =>
  said('insertContents', { where, from, to, title, label })
export const updateContents = (
  how: { readonly contents?: string; readonly from?: number; readonly to?: number } = {},
): RawEdit => said('updateContents', { ...how })
export const reviewChanges = (changes: 'all' | readonly string[], accept: boolean, by?: string): RawEdit =>
  said('reviewChanges', { changes, accept, by })
export const linkTo = (at: string, artifact: string, address: string, part?: Reach, format?: string): RawEdit =>
  said('linkTo', { at, artifact, address, part, format })
export const updateLinks = (
  links: 'all' | readonly string[],
  sourceRevisions?: readonly { readonly artifact: string; readonly revision: number }[],
): RawEdit => said('updateLinks', { links, ...(sourceRevisions === undefined ? {} : { sourceRevisions }) })
export const removeLink = (at: string): RawEdit => said('removeLink', { at, oldIsFine: true })
export const addComment = (at: string, text: string): RawEdit => said('addComment', { at, text })
export const replyToComment = (comment: string, text: string): RawEdit => said('replyToComment', { comment, text })
export const editComment = (comment: string, text: string): RawEdit => said('editComment', { comment, text })
export const resolveComment = (comment: string, open: boolean): RawEdit => said('resolveComment', { comment, open })
export const deleteComment = (comment: string): RawEdit => said('deleteComment', { comment })
export const citeSource = (
  at: string,
  source: {
    readonly web?: string
    readonly upload?: string
    readonly page?: number
    readonly quote?: string
    readonly note?: string
  },
): RawEdit => said('citeSource', { at, ...source })
export const removeSource = (at: string): RawEdit => said('removeSource', { at })

export const changeDrawing = (at: string, change: DrawingChange): RawEdit => said('drawing', { at, change })
