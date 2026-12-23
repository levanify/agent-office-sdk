import type { Stroke } from '../model/slide-ink.ts'
import type { ShapePathEdit } from '../model/path-input.ts'
import type { z } from 'zod'
import type { DiagramEdit } from '../model/diagram-tree.ts'
import type { ProofSelection } from '../model/proofing.ts'
import type { FormatGroup } from '../model/format-transfer.ts'
import type { PlaceholderEdit } from '../model/design-placeholders.ts'
import type { ThemeTokens } from '../model/theme-tokens.ts'
import type { ModelViewEdit } from '../model/model-view-input.ts'
import type { Clip } from '../model/media.ts'
import type { PathInput } from '../model/motion-path.ts'
import type { BuildInput } from '../model/builds.ts'
import type { NavigationAction } from '../model/navigation.ts'
import type { MorphMatch } from '../model/pair-shapes.ts'
import type { SlideRange } from '../model/slide-show.ts'
import type { SlideTiming } from '../model/transition.ts'
import type { RawEdit } from '@office/core'
import type { Mekko } from '@office/draw'
import type { Box } from '../model/position.ts'

export interface Placing {
  readonly x?: number
  readonly y?: number
  readonly moveX?: number
  readonly moveY?: number
  readonly width?: number
  readonly height?: number
  readonly rotation?: number
  readonly flipH?: boolean
  readonly flipV?: boolean
}
export type Align = 'left' | 'centre' | 'right' | 'top' | 'middle' | 'bottom'
export type Colour =
  | string
  | { readonly theme: string; readonly lighter?: number; readonly darker?: number }
  | { readonly fixed: string; readonly opacity?: number }
type Say<Name extends string, Field extends string = never> = RawEdit & { readonly edit: Name } & Readonly<
    Record<Field, unknown>
  >

export const hundredth = (n: number): number => Math.round(n * 100) / 100
const rounded = (box: Placing): Placing =>
  Object.fromEntries(
    Object.entries(box).map(([name, value]) => [name, typeof value === 'number' ? hundredth(value) : value]),
  )
export const setPosition = (shapes: readonly string[], to: Placing): Say<'setPosition', 'shapes'> => ({
  edit: 'setPosition',
  shapes,
  ...rounded(to),
})
export const arrangeShapes = (
  shapes: readonly string[],
  how: {
    readonly align?: Align
    readonly distribute?: 'across' | 'down'
    readonly to?: 'shapes' | 'slide'
    readonly order?: 'front' | 'forward' | 'backward' | 'back'
    readonly read?: 'listed' | 'painted'
  },
): RawEdit => ({ edit: 'arrangeShapes', shapes, ...how })
export const groupShapes = (shapes: readonly string[], group: boolean): RawEdit => ({
  edit: 'groupShapes',
  shapes,
  group,
})
export const copyShapes = (
  shapes: readonly string[],
  to: string,
  by?: { readonly moveX: number; readonly moveY: number },
): RawEdit => ({ edit: 'copyShapes', shapes, to, ...(by === undefined ? {} : rounded(by)) })
export const deleteShapes = (shapes: readonly string[]): RawEdit => ({ edit: 'deleteShapes', shapes })
export const setShapeStyle = (shapes: readonly string[], look: Readonly<Record<string, unknown>>): RawEdit => ({
  edit: 'setShapeStyle',
  shapes,
  look,
})
export const addInk = (slide: string, strokes: readonly Stroke[]): Say<'addInk'> => ({ edit: 'addInk', slide, strokes })
export const addShape = (
  slide: string,
  kind: string,
  position: Box & Partial<Pick<Placing, 'flipH' | 'flipV'>>,
  more: Readonly<Record<string, unknown>> = {},
): RawEdit => ({ edit: 'addShape', slide, kind, position: rounded({ ...position }), ...more })

export const setModelView = (input: ModelViewEdit): Say<'setModelView'> => ({ edit: 'setModelView', ...input })
export const addPicture = (
  at: string,
  upload: string,
  description: string,
  position?: { readonly x: number; readonly y: number },
): RawEdit => ({
  edit: 'addPicture',
  at,
  upload,
  description,
  ...(position === undefined ? {} : { position: rounded(position) }),
})
export const replacePicture = (picture: string, upload: string): RawEdit => ({
  edit: 'replacePicture',
  picture,
  upload,
})
export const cropPicture = (
  picture: string,
  shares: Readonly<Record<'left' | 'top' | 'right' | 'bottom', number>>,
): RawEdit => ({ edit: 'cropPicture', picture, ...shares })

export type SlideSpot = 'start' | 'end' | { readonly after: string } | { readonly before: string }
export const addSlide = (layout: string, where: SlideSpot): RawEdit => ({ edit: 'addSlide', layout, where })
export const duplicateSlide = (slide: string, where?: SlideSpot): RawEdit => ({
  edit: 'duplicateSlide',
  slide,
  ...(where === undefined ? {} : { where }),
})
export const moveSlides = (slides: readonly string[], where: SlideSpot): RawEdit => ({
  edit: 'moveSlides',
  slides,
  where,
})
export const deleteSlides = (slides: readonly string[]): RawEdit => ({ edit: 'deleteSlides', slides })
export const setSlideSize = (width: number, height: number, resizePolicy: 'fit' | 'crop'): RawEdit => ({
  edit: 'setSlideSize',
  width,
  height,
  orientation: width > height ? 'landscape' : 'portrait',
  resizePolicy,
})
export const setSlide = (
  slide: string,
  to: SlideTiming & {
    readonly matches?: readonly MorphMatch[]
    readonly layout?: string
    readonly hidden?: boolean
    readonly section?: string | null
  },
): RawEdit => ({ edit: 'setSlide', slide, ...to })
export const setShow = (to: { readonly loop?: boolean; readonly slides?: SlideRange | null }): RawEdit => ({
  edit: 'setShow',
  ...to,
})
export const setSection = (
  slides: readonly string[],
  to: {
    readonly collapsed?: boolean
    readonly name?: string
    readonly where?: { readonly before: string } | { readonly after: string }
  },
): RawEdit => ({ edit: 'setSection', slides, ...to })
export const setDesignLayout = (
  action: 'createMaster' | 'createLayout' | 'editMaster' | 'editLayout' | 'bind',
  layout: number,
  fields: { readonly name?: string; readonly slide?: string; readonly placeholders?: readonly PlaceholderEdit[] },
): RawEdit => ({ edit: 'setDesignLayout', action, layout, ...fields })
export const setTheme = (scope: 'all' | { readonly slide: string }, { colors, fonts }: ThemeTokens): RawEdit => ({
  edit: 'setTheme',
  scope,
  colors,
  fonts,
})
export const setBackground = (slides: readonly string[], background: unknown): RawEdit => ({
  edit: 'setBackground',
  slides,
  background,
})
export const setSlideNumbers = (to: {
  readonly start?: number
  readonly slides?: readonly string[]
  readonly format?: string | null
}): RawEdit => ({ edit: 'setSlideNumbers', ...to })
export const setFooter = (to: {
  readonly slides?: readonly string[]
  readonly number?: boolean
  readonly date?: boolean | string
  readonly text?: string | null
}): RawEdit => ({ edit: 'setFooter', ...to })
export const setPrintMaster = (
  kind: 'notes' | 'handout',
  fields: { readonly header?: string; readonly footer?: string; readonly slots?: number },
): RawEdit => ({ edit: 'setPrintMaster', kind, ...fields })
export const setNotes = (slide: string, text: string): RawEdit => ({ edit: 'setNotes', slide, text })

export const addTable = (slide: string, position: Box, rows: number, columns: number): RawEdit => ({
  edit: 'addTable',
  slide,
  position: rounded({ ...position }),
  rows,
  columns,
})
export const insertTableRows = (table: string, before: number, count: number): RawEdit => ({
  edit: 'insertTableRows',
  table,
  before,
  count,
})
export const insertTableColumns = (table: string, before: number, count: number): RawEdit => ({
  edit: 'insertTableColumns',
  table,
  before,
  count,
})
export const deleteTableRows = (table: string, rows: readonly number[]): RawEdit => ({
  edit: 'deleteTableRows',
  table,
  rows,
})
export const deleteTableColumns = (table: string, columns: readonly number[]): RawEdit => ({
  edit: 'deleteTableColumns',
  table,
  columns,
})
export const mergeTableCells = (table: string, cells: string, merge: boolean): RawEdit => ({
  edit: 'mergeTableCells',
  table,
  cells,
  merge,
})
export const setTableCells = (
  table: string,
  cells: string,
  to: {
    readonly content?: unknown
    readonly source?: { readonly artifact: string; readonly range: string }
    readonly style?: Readonly<Record<string, unknown>>
  },
): RawEdit => ({ edit: 'setTableCells', table, cells, ...to })
export const setTableLayout = (table: string, to: Readonly<Record<string, unknown>>): RawEdit => ({
  edit: 'setTableLayout',
  table,
  ...to,
})

export interface Part {
  readonly from: number
  readonly to: number
}
const within = (part: Part | undefined): { readonly part?: Part } => (part === undefined ? {} : { part })
export const setText = (at: string, text: string, part?: Part, linksMayGo = false): RawEdit => ({
  edit: 'setText',
  at,
  text,
  ...within(part),
  ...(linksMayGo ? { linksMayGo } : {}),
})
export const setTextStyle = (at: string, style: Readonly<Record<string, unknown>>, part?: Part): RawEdit => ({
  edit: 'setTextStyle',
  at,
  style,
  ...within(part),
})
export const moveParagraphs = (at: string, paragraphs: readonly number[], to: number): RawEdit => ({
  edit: 'moveParagraphs',
  at,
  paragraphs,
  to,
})
export const setParagraphStyle = (at: string, style: Readonly<Record<string, unknown>>, part?: Part): RawEdit => ({
  edit: 'setParagraphStyle',
  at,
  style,
  ...within(part),
})
export const applyProofing = (selection: ProofSelection): RawEdit => ({ edit: 'applyProofing', ...selection })
export const replaceText = (
  find: string,
  replacement: string,
  how: {
    readonly in?: readonly string[]
    readonly includeNotes?: boolean
    readonly matchCase: boolean
    readonly wholeWords: boolean
  },
): RawEdit => ({ edit: 'replaceText', find, replacement, ...how })
export const setMedia = (
  at: string,
  options: Partial<Omit<Clip, 'kind' | 'format' | 'durationMs'>> & {
    readonly upload?: string
    readonly poster?: string
    readonly name?: string
    readonly position?: Box
  },
): RawEdit => ({ edit: 'setMedia', at, ...options })
export const setObject = (
  at: string,
  options: { readonly upload?: string; readonly preview?: string; readonly name?: string },
): RawEdit => ({ edit: 'setObject', at, ...options })
export const setBuilds = (
  slide: string,
  motion: { readonly builds: readonly BuildInput[] } | { readonly paths: readonly PathInput[] },
): RawEdit => ({
  edit: 'setBuilds',
  slide,
  ...motion,
})
export const setNavigation = (at: string, trigger: 'click' | 'hover', action: NavigationAction | null): RawEdit => ({
  edit: 'setNavigation',
  at,
  trigger,
  action,
})
export const setHyperlink = (
  at: string,
  to: string | null,
  how: { readonly part?: Part; readonly whole?: boolean; readonly tip?: string } = {},
): RawEdit => ({ edit: 'setHyperlink', at, to, ...how })

export const addMekko = (slide: string, data: Mekko, position: Box, horizontal: boolean, name: string): RawEdit => ({
  edit: 'addMekko',
  slide,
  ...data,
  position,
  horizontal,
  ...(name.trim() === '' ? {} : { name: name.trim() }),
})
export const addChart = (
  on: string,
  kind: string,
  data: unknown,
  title: string,
  place: Partial<Box> = {},
): RawEdit => ({
  edit: 'addChart',
  on,
  kind,
  data,
  ...(title === '' ? {} : { title }),
  ...(Object.keys(place).length === 0 ? {} : { position: rounded({ ...place }) }),
})

export const linkTo = (
  at: string,
  from: { readonly artifact: string; readonly address: string; readonly format?: string },
  part?: Part,
): RawEdit => ({ edit: 'linkTo', at, ...from, ...within(part) })
export const updateLinks = (
  links: readonly string[] | 'all',
  sourceRevisions?: readonly { readonly artifact: string; readonly revision: number }[],
): RawEdit => ({ edit: 'updateLinks', links, ...(sourceRevisions === undefined ? {} : { sourceRevisions }) })
export const removeLink = (at: string): RawEdit => ({ edit: 'removeLink', at, oldIsFine: true })
export const addComment = (at: string, text: string): RawEdit => ({ edit: 'addComment', at, text })
export const replyToComment = (comment: string, text: string): RawEdit => ({ edit: 'replyToComment', comment, text })
export const editComment = (comment: string, text: string): RawEdit => ({ edit: 'editComment', comment, text })
export const resolveComment = (comment: string, open: boolean): RawEdit => ({
  edit: 'resolveComment',
  comment,
  ...(open ? { open } : {}),
})
export const deleteComment = (comment: string): RawEdit => ({ edit: 'deleteComment', comment })
export const citeSource = (at: string, source: Readonly<Record<string, unknown>>): RawEdit => ({
  edit: 'citeSource',
  at,
  ...source,
})
export const removeSource = (at: string): RawEdit => ({ edit: 'removeSource', at })

type DiagramRequest = z.input<typeof DiagramEdit>
type Fields<T> = T extends { readonly diagram: string } ? Omit<T, 'diagram'> : never
export type DiagramChange = Fields<DiagramRequest>
export const setDiagram = (request: DiagramRequest): RawEdit => ({ edit: 'setDiagram', ...request })

export const setShapePath = (request: z.input<typeof ShapePathEdit>): RawEdit => ({ edit: 'setShapePath', ...request })
export const copyFormat = (
  source: string,
  targets: readonly string[],
  attributes: readonly FormatGroup[],
): RawEdit => ({ edit: 'copyFormat', source, targets, attributes })
