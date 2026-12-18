import type { RawEdit } from '@office/core'
import type { Box } from '../model/position.ts'

export interface Placing { readonly x?: number; readonly y?: number; readonly moveX?: number; readonly moveY?: number; readonly width?: number; readonly height?: number; readonly rotation?: number; readonly flipH?: boolean; readonly flipV?: boolean }
export type Align = 'left' | 'centre' | 'right' | 'top' | 'middle' | 'bottom'
export type Colour = string | { readonly theme: string; readonly lighter?: number; readonly darker?: number } | { readonly fixed: string; readonly opacity?: number }
type Say<Name extends string, Field extends string = never> = RawEdit & { readonly edit: Name } & Readonly<Record<Field, unknown>>

export const hundredth = (n: number): number => Math.round(n * 100) / 100
const rounded = (box: Placing): Placing => Object.fromEntries(Object.entries(box).map(([name, value]) => [name, typeof value === 'number' ? hundredth(value) : value]))
export const setPosition = (shapes: readonly string[], to: Placing): Say<'setPosition', 'shapes'> => ({ edit: 'setPosition', shapes, ...rounded(to) })
export const arrangeShapes = (shapes: readonly string[], how: { readonly align?: Align; readonly distribute?: 'across' | 'down'; readonly to?: 'shapes' | 'slide'; readonly order?: 'front' | 'forward' | 'backward' | 'back' }): RawEdit => ({ edit: 'arrangeShapes', shapes, ...how })
export const groupShapes = (shapes: readonly string[], group: boolean): RawEdit => ({ edit: 'groupShapes', shapes, group })
export const copyShapes = (shapes: readonly string[], to: string, by?: { readonly moveX: number; readonly moveY: number }): RawEdit => ({ edit: 'copyShapes', shapes, to, ...(by === undefined ? {} : rounded(by)) })
export const deleteShapes = (shapes: readonly string[]): RawEdit => ({ edit: 'deleteShapes', shapes })
export const setShapeStyle = (shapes: readonly string[], look: Readonly<Record<string, unknown>>): RawEdit => ({ edit: 'setShapeStyle', shapes, look })
export const addShape = (slide: string, kind: string, position: Box & Partial<Pick<Placing, 'flipH' | 'flipV'>>, more: Readonly<Record<string, unknown>> = {}): RawEdit => ({ edit: 'addShape', slide, kind, position: rounded({ ...position }), ...more })

export const addPicture = (at: string, picture: string, description: string, position?: { readonly x: number; readonly y: number }): RawEdit => ({ edit: 'addPicture', at, picture, description, ...(position === undefined ? {} : { position: rounded(position) }) })
export const replacePicture = (picture: string, by: string): RawEdit => ({ edit: 'replacePicture', picture, with: by })
export const cropPicture = (picture: string, shares: Readonly<Record<'left' | 'top' | 'right' | 'bottom', number>>): RawEdit => ({ edit: 'cropPicture', picture, ...shares })

export type SlideSpot = 'start' | 'end' | { readonly after: string } | { readonly before: string }
export const addSlide = (layout: string, position: SlideSpot): RawEdit => ({ edit: 'addSlide', layout, position })
export const duplicateSlide = (slide: string, position?: SlideSpot): RawEdit => ({ edit: 'duplicateSlide', slide, ...(position === undefined ? {} : { position }) })
export const moveSlides = (slides: readonly string[], position: SlideSpot): RawEdit => ({ edit: 'moveSlides', slides, position })
export const deleteSlides = (slides: readonly string[]): RawEdit => ({ edit: 'deleteSlides', slides })
export const setSlide = (slide: string, to: { readonly layout?: string; readonly hidden?: boolean; readonly section?: string | null }): RawEdit => ({ edit: 'setSlide', slide, ...to })
export const setBackground = (slides: readonly string[], background: unknown): RawEdit => ({ edit: 'setBackground', slides, background })
export const setFooter = (to: { readonly slides?: readonly string[]; readonly number?: boolean; readonly date?: boolean | string; readonly text?: string | null }): RawEdit => ({ edit: 'setFooter', ...to })
export const setNotes = (slide: string, text: string): RawEdit => ({ edit: 'setNotes', slide, text })

export const addTable = (slide: string, position: Box, rows: number, columns: number): RawEdit => ({ edit: 'addTable', slide, position: rounded({ ...position }), rows, columns })
export const insertTableRows = (table: string, before: number, count: number): RawEdit => ({ edit: 'insertTableRows', table, before, count })
export const insertTableColumns = (table: string, before: number, count: number): RawEdit => ({ edit: 'insertTableColumns', table, before, count })
export const deleteTableRows = (table: string, rows: readonly number[]): RawEdit => ({ edit: 'deleteTableRows', table, rows })
export const deleteTableColumns = (table: string, columns: readonly number[]): RawEdit => ({ edit: 'deleteTableColumns', table, columns })
export const mergeTableCells = (table: string, cells: string, merge: boolean): RawEdit => ({ edit: 'mergeTableCells', table, cells, merge })
export const setTableCells = (table: string, cells: string, to: { readonly content?: unknown; readonly style?: Readonly<Record<string, unknown>> }): RawEdit => ({ edit: 'setTableCells', table, cells, ...to })
export const setTableLayout = (table: string, to: Readonly<Record<string, unknown>>): RawEdit => ({ edit: 'setTableLayout', table, ...to })

export interface Part { readonly from: number; readonly to: number }
const within = (part: Part | undefined): { readonly part?: Part } => (part === undefined ? {} : { part })
export const setText = (at: string, text: string, part?: Part): RawEdit => ({ edit: 'setText', at, text, ...within(part) })
export const setTextStyle = (at: string, style: Readonly<Record<string, unknown>>, part?: Part): RawEdit => ({ edit: 'setTextStyle', at, style, ...within(part) })
export const setParagraphStyle = (at: string, style: Readonly<Record<string, unknown>>, part?: Part): RawEdit => ({ edit: 'setParagraphStyle', at, style, ...within(part) })
export const replaceText = (find: string, replacement: string, how: { readonly in?: readonly string[]; readonly matchCase: boolean; readonly wholeWords: boolean }): RawEdit => ({ edit: 'replaceText', find, replacement, ...how })
export const setHyperlink = (at: string, to: string | null, how: { readonly part?: Part; readonly whole?: boolean; readonly tip?: string } = {}): RawEdit => ({ edit: 'setHyperlink', at, to, ...how })

export const addChart = (on: string, kind: string, data: unknown, title: string, place: Partial<Box> = {}): RawEdit => ({ edit: 'addChart', on, kind, data, ...(title === '' ? {} : { title }), ...rounded({ ...place }) })
export const setChartData = (chart: string, data: unknown): RawEdit => ({ edit: 'setChartData', chart, data })
export const addSeries = (chart: string, what: Readonly<Record<string, unknown>>): RawEdit => ({ edit: 'addSeries', chart, ...what })
export const removeSeries = (chart: string, series: number): RawEdit => ({ edit: 'removeSeries', chart, series })
export const moveSeries = (chart: string, series: number, to: number): RawEdit => ({ edit: 'moveSeries', chart, series, to })
export const setSeries = (chart: string, series: number | 'all', to: Readonly<Record<string, unknown>>): RawEdit => ({ edit: 'setSeries', chart, series, ...to })
export const setAxis = (chart: string, axis: string, to: Readonly<Record<string, unknown>>): RawEdit => ({ edit: 'setAxis', chart, axis, ...to })
export const setFinanceParts = (chart: string, to: Readonly<Record<string, unknown>>): RawEdit => ({ edit: 'setFinanceParts', chart, ...to })
export const setChartText = (chart: string, to: Readonly<Record<string, unknown>>): RawEdit => ({ edit: 'setChartText', chart, ...to })
export const setChartStyle = (chart: string, to: Readonly<Record<string, unknown>>): RawEdit => ({ edit: 'setChartStyle', chart, ...to })
export const copyChart = (chart: string, to: string): RawEdit => ({ edit: 'copyChart', chart, to })

export const linkTo = (at: string, from: { readonly artifact: string; readonly address: string; readonly format?: string }, part?: Part): RawEdit => ({ edit: 'linkTo', at, ...from, ...within(part) })
export const updateLinks = (links: readonly string[] | 'all'): RawEdit => ({ edit: 'updateLinks', links })
export const removeLink = (at: string): RawEdit => ({ edit: 'removeLink', at })
export const addComment = (at: string, text: string): RawEdit => ({ edit: 'addComment', at, text })
export const replyToComment = (comment: string, text: string): RawEdit => ({ edit: 'replyToComment', comment, text })
export const editComment = (comment: string, text: string): RawEdit => ({ edit: 'editComment', comment, text })
export const resolveComment = (comment: string, open: boolean): RawEdit => ({ edit: 'resolveComment', comment, ...(open ? { open } : {}) })
export const deleteComment = (comment: string): RawEdit => ({ edit: 'deleteComment', comment })
export const citeSource = (at: string, source: Readonly<Record<string, unknown>>): RawEdit => ({ edit: 'citeSource', at, ...source })
export const removeSource = (at: string): RawEdit => ({ edit: 'removeSource', at })
