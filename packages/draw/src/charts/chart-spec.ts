import type { NonEmpty } from '@office/core'
import type { Element } from '@office/ooxml'

export type Value = number | string | null
export interface KeptBeside {
  readonly from: string | undefined
  readonly inReference: readonly Element[]
  readonly inCache: readonly Element[]
}
export interface Data {
  readonly values: readonly Value[]
  readonly from?: string | undefined
  readonly format?: string | undefined
  readonly formats?: readonly (readonly [number, string])[] | undefined
  readonly kept?: KeptBeside | undefined
}
export interface Name {
  readonly text: string
  readonly from?: string | undefined
  readonly kept?: KeptBeside | undefined
}

export interface RowLabels {
  readonly kind: 'none' | 'text' | 'numbers' | 'levels'
  readonly levels: readonly (readonly Value[])[]
  readonly from?: string | undefined
  readonly format?: string | undefined
  readonly formats?: Data['formats']
}
export interface Rows {
  readonly keys: readonly number[]
  readonly labels: RowLabels
}

export interface PointStyle {
  readonly key: number
  readonly parts: readonly Element[]
}
export interface GroupMark {
  readonly path: readonly string[]
  readonly keys: readonly number[]
  readonly mark: Element
}
export const labelTints = ['light1', 'dark1'] as const
export type LabelTint = (typeof labelTints)[number]
export type PointLabel =
  | { readonly key: number; readonly gone: true; readonly kept: readonly Element[] }
  | {
      readonly key: number
      readonly gone?: undefined
      readonly tint?: undefined
      readonly inheritText?: true
      readonly parts: readonly Element[]
    }
  | { readonly key: number; readonly gone?: undefined; readonly tint: LabelTint }
export const labelContents = ['value', 'category', 'series', 'percent', 'size', 'key'] as const
export type LabelContent = (typeof labelContents)[number]
export const labelPlaces = [
  'above',
  'below',
  'left',
  'right',
  'centre',
  'inside_end',
  'inside_base',
  'outside_end',
  'best',
] as const
export type LabelPlace = (typeof labelPlaces)[number]
export interface NumberLook {
  readonly code: string
  readonly linked: boolean
}
export interface CellTexts {
  readonly texts: readonly (string | null)[]
  readonly from?: string | undefined
}
export interface Labels {
  readonly gone: boolean
  readonly shows: readonly LabelContent[]
  readonly place?: LabelPlace | undefined
  readonly format?: NumberLook | undefined
  readonly look?: Element | undefined
  readonly words?: Element | undefined
  readonly separator?: string | undefined
  readonly cells?: CellTexts | undefined
  readonly points: readonly PointLabel[]
  readonly kept: readonly Element[]
}

interface AnySeries {
  readonly withoutValues?: boolean | undefined
  readonly number: number
  readonly name?: Name | undefined
  readonly look?: Element | undefined
  readonly marker?: Element | undefined
  readonly smooth: boolean
  readonly points: readonly PointStyle[]
  readonly labels?: Labels | undefined
  readonly kept: readonly Element[]
}
export interface LookBefore {
  readonly drawn: GroupKind
  readonly look?: Element | undefined
  readonly marker?: Element | undefined
  readonly smooth: boolean
}
export const lineBlanks = ['gap', 'joined'] as const
export type LineBlanks = (typeof lineBlanks)[number]
export interface Line extends AnySeries {
  readonly lineBlanks?: LineBlanks | undefined
  readonly before?: LookBefore | undefined
  readonly values: Data
  readonly groups?: readonly GroupMark[] | undefined
  readonly waiting?: readonly Element[] | undefined
  readonly ownLabels?: Element | undefined
  readonly besideLabels?: KeptBeside | undefined
}
export interface Dots extends AnySeries {
  readonly keys: readonly number[]
  readonly x: Data
  readonly y: Data
  readonly size?: Data | undefined
}

export const flatKinds = ['area', 'column', 'bar', 'line'] as const
export const roundKinds = ['radar', 'filled_radar'] as const
export const stockKinds = ['candlestick', 'high_low_close'] as const
export type StockKind = (typeof stockKinds)[number]
export const stockNamed = (kind: string): StockKind | undefined => stockKinds.find((stock) => stock === kind)
export const isStock = (kind: string): boolean => stockNamed(kind) !== undefined
export const groupKinds = [...flatKinds, ...roundKinds, ...stockKinds] as const
export type GroupKind = (typeof groupKinds)[number]
export const blockKinds = ['funnel', 'treemap', 'sunburst'] as const
export type BlockKind = (typeof blockKinds)[number]
export type Stack = 'none' | 'stacked' | 'percent'
export interface Group {
  readonly kind: GroupKind
  readonly stack: Stack
  readonly on: 'first' | 'second'
  readonly gap?: number | undefined
  readonly overlap?: number | undefined
  readonly varied: boolean
  readonly series: NonEmpty<Line>
  readonly kept: readonly Element[]
}

export type Crossing = 'auto' | 'least' | 'most' | number
export type TickMark = 'none' | 'in' | 'out' | 'cross'
export interface Title extends Name {
  readonly rich?: Element | undefined
  readonly overlay: boolean
  readonly look?: Element | undefined
  readonly words?: Element | undefined
  readonly layout?: Element | undefined
  readonly keptInTitle?: Element | undefined
}
export interface Grid {
  readonly look?: Element | undefined
}
export interface Axis {
  readonly deleted?: boolean | undefined
  readonly kind: 'labels' | 'dates' | 'numbers'
  readonly hidden: boolean
  readonly side: 'bottom' | 'left' | 'right' | 'top'
  readonly backwards: boolean
  readonly least?: number | undefined
  readonly most?: number | undefined
  readonly log?: number | undefined
  readonly every?: number | undefined
  readonly minorEvery?: number | undefined
  readonly grid?: Grid | undefined
  readonly minorGrid?: Grid | undefined
  readonly title?: Title | undefined
  readonly format?: NumberLook | undefined
  readonly marks: TickMark
  readonly minorMarks: TickMark
  readonly labels: 'next' | 'low' | 'high' | 'none'
  readonly look?: Element | undefined
  readonly words?: Element | undefined
  readonly crosses: Crossing
  readonly between: boolean
  readonly unit?:
    { readonly size: number; readonly label?: Element | undefined; readonly kept?: Element | undefined } | undefined
  readonly keptInScale?: Element | undefined
  readonly kept: readonly Element[]
}
export interface Axes {
  readonly x: Axis
  readonly y: Axis
}

export interface SlicePin {
  readonly series: number
  readonly key: number
  readonly endAt: 0 | 90 | 180 | 270
}
export type Plot =
  | {
      readonly kind: 'axes'
      readonly sharedPoints?: { readonly series: readonly Dots[]; readonly coordinate: 'x' | 'y' }
      readonly rows: Rows
      readonly groups: NonEmpty<Group>
      readonly first: Axes
      readonly second?: Axes | undefined
    }
  | {
      readonly kind: 'dots'
      readonly sized: boolean
      readonly style: string
      readonly series: NonEmpty<Dots>
      readonly first: Axes
      readonly scale?: number | undefined
      readonly varied: boolean
      readonly kept: readonly Element[]
    }
  | {
      readonly kind: 'pie'
      readonly rows: Rows
      readonly shown: Line
      readonly notShown: readonly Line[]
      readonly turned: number
      readonly pin?: SlicePin | undefined
      readonly varied: boolean
      readonly kept: readonly Element[]
    }
  | {
      readonly kind: 'rings'
      readonly rows: Rows
      readonly series: NonEmpty<Line>
      readonly hole: number
      readonly turned: number
      readonly pin?: SlicePin | undefined
      readonly varied: boolean
      readonly kept: readonly Element[]
    }
  | {
      readonly kind: 'blocks'
      readonly drawn: BlockKind
      readonly rows: Rows
      readonly series: NonEmpty<Line>
      readonly shell: Element
      readonly kept: readonly Element[]
    }

export interface Legend {
  readonly side: 'right' | 'left' | 'top' | 'bottom' | 'corner'
  readonly overlay: boolean
  readonly leftOut: readonly number[]
  readonly layout?: Element | undefined
  readonly look?: Element | undefined
  readonly words?: Element | undefined
  readonly kept: readonly Element[]
}

export type Source =
  | { readonly kind: 'table'; readonly sheet: string; readonly row: number; readonly column: number }
  | { readonly kind: 'placed' }

export type Finance =
  | {
      readonly kind: 'bridge'
      readonly steps: Data
      readonly totals: readonly number[]
      readonly parts: Readonly<
        Record<'base' | 'up' | 'down' | 'total' | 'upBelow' | 'downBelow' | 'joinA' | 'joinB' | 'joinC' | 'top', number>
      >
    }
  | {
      readonly kind: 'football_field'
      readonly low: Data
      readonly high: Data
      readonly middle?: Data | undefined
      readonly parts: Readonly<Record<'base' | 'lower' | 'upper' | 'tail', number>>
    }
  | {
      readonly kind: 'gauge'
      readonly dial: Data
      readonly parts: Readonly<Record<'text' | 'limits' | 'bands' | 'value', number>>
    }
  | { readonly kind: 'stacked_totals'; readonly total: number }
  | {
      readonly kind: 'growth'
      readonly arrow: number
      readonly series: number
      readonly fromRow: number
      readonly toRow: number
      readonly periods?: number | undefined
    }

export interface Straight {
  readonly series: number
  readonly averageOf?: number | undefined
}

export interface Pareto {
  readonly threshold?: number | undefined
}

export interface ChartSpec {
  readonly alignClusterLabels?: boolean | undefined
  readonly pareto?: Pareto | undefined
  readonly plot: Plot
  readonly title?: Title | undefined
  readonly titleGone: boolean
  readonly legend?: Legend | undefined
  readonly table?: Element | undefined
  readonly layout?: Element | undefined
  readonly plotLook?: Element | undefined
  readonly look?: Element | undefined
  readonly words?: Element | undefined
  readonly blanks: 'gap' | 'zero' | 'joined'
  readonly onlyVisible: boolean
  readonly from1904: boolean
  readonly source: Source
  readonly finance?: Finance | undefined
  readonly straights: readonly Straight[]
  readonly nextSeries: number
  readonly nextRow: number
  readonly keptOutside: readonly Element[]
  readonly keptInside: readonly Element[]
  readonly keptInPlot: readonly Element[]
  readonly prefixes: readonly (readonly [string, string])[]
}
