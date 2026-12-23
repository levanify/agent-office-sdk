import { child, elementsOf, type Element } from '@office/ooxml'
import type { Frame, Instruction } from '../model/drawing.ts'
import { rectangle } from '../text/draw-line.ts'
import { categoryBand, noBand, numberBand, type LabelBand } from './axis-labels.ts'
import { valueOf } from './assembled.ts'
import { builtInUnits } from './chart-rules.data.ts'
import { linesOf } from './chart.ts'
import type { Axes, Axis, ChartSpec, Title } from './chart-spec.ts'
import { errorExtent } from './series-analysis.ts'
import {
  blanksOf,
  categoriesOf,
  dotAt,
  isPercent,
  unitNames,
  valueExtent,
  type Categories,
  type Dot,
} from './chart-scales.ts'
import { formatOf, shown } from './formats-of-values.ts'
import type { ChartWords, WordStyle, Written } from './chart-words.ts'
import { reach } from './chart-words.ts'
import { extentOf, numberScale, type Room, type Scale } from './scale.ts'

export interface DrawnAxis {
  readonly axis: Axis
  readonly horizontal: boolean
  readonly stands: number
  readonly ticks: readonly number[]
  readonly minor: readonly number[]
  readonly band: LabelBand
  readonly end: 'low' | 'high'
  readonly labelsAt: number
  readonly clear: number
  readonly title: { readonly written: Written; readonly turn: number; readonly layout: Element | undefined } | undefined
  readonly unit: Written | undefined
  readonly between: boolean
}
export interface Side {
  readonly categories: Categories | undefined
  readonly across: Scale | undefined
  readonly scale: Scale
  readonly x: DrawnAxis
  readonly y: DrawnAxis
}
export interface PlotSpace {
  readonly frame: Frame
  readonly flat: boolean
  readonly first: Side
  readonly second: Side | undefined
}
export const tickLength = 4
const gapToLabels = 4,
  gapToTitle = 4

export const clipped = (
  { x, y, width, height }: Frame,
  inside: readonly Instruction[],
  over = 1,
): readonly Instruction[] =>
  inside.length === 0
    ? []
    : [{ kind: 'clip', path: rectangle(x - over, y - over, width + 2 * over, height + 2 * over), inside }]
export function manual(layout: Element | undefined, name: string): number | undefined {
  const n = Number(valueOf(child(layout, 'c:manualLayout'), name) ?? 'x')
  return Number.isFinite(n) ? n : undefined
}
export function manualFrame(layout: Element | undefined, whole: Frame): Frame | undefined {
  const x = manual(layout, 'c:x'),
    y = manual(layout, 'c:y'),
    w = manual(layout, 'c:w'),
    h = manual(layout, 'c:h'),
    edge = valueOf(child(layout, 'c:manualLayout'), 'c:xMode') === 'edge'
  return x === undefined || y === undefined || w === undefined || h === undefined || !edge
    ? undefined
    : { x: whole.x + x * whole.width, y: whole.y + y * whole.height, width: w * whole.width, height: h * whole.height }
}
const leastShare = 0.2
const held = (length: number, before: number, after: number): { readonly before: number; readonly length: number } => {
  const most = length * (1 - leastShare),
    share = Math.min(1, most / (before + after))
  return { before: before * share, length: length - (before + after) * share }
}
const size = (horizontal: boolean, frame: Frame): number => (horizontal ? frame.width : frame.height)

export class SpacePlanner {
  readonly #spec: ChartSpec
  readonly #words: ChartWords
  readonly #whole: Frame
  constructor(spec: ChartSpec, words: ChartWords, whole: Frame) {
    this.#spec = spec
    this.#words = words
    this.#whole = whole
  }
  plan(area: Frame, below: number, aside: number): PlotSpace {
    const { layout } = this.#spec,
      given = manualFrame(layout, this.#whole),
      inner = given !== undefined && valueOf(child(layout, 'c:manualLayout'), 'c:layoutTarget') === 'inner',
      room = given ?? area
    if (inner) return this.#sides(room)
    let frame = room
    for (let i = 0; i < 4; i++) {
      const space = this.#sides(frame),
        need = this.#needed(space),
        across = held(room.width, Math.max(need.left, aside), need.right),
        down = held(room.height, need.top, need.bottom + below),
        next = { x: room.x + across.before, y: room.y + down.before, width: across.length, height: down.length }
      if (
        Math.abs(next.width - frame.width) +
          Math.abs(next.height - frame.height) +
          Math.abs(next.x - frame.x) +
          Math.abs(next.y - frame.y) <
        0.5
      )
        break
      frame = next
    }
    return this.#sides(frame)
  }
  #sides(frame: Frame): PlotSpace {
    const { plot } = this.#spec,
      flat = plot.kind === 'axes' && plot.groups.some((g) => g.kind === 'bar'),
      second = plot.kind === 'axes' ? plot.second : undefined
    if (plot.kind !== 'axes' && plot.kind !== 'dots') throw new Error('This kind has no axes')
    return {
      frame,
      flat,
      first: this.#side(plot.first, 'first', frame, flat),
      second: second === undefined ? undefined : this.#side(second, 'second', frame, flat),
    }
  }
  #line(style: WordStyle): number {
    return this.#words.write('Ag', style).height
  }
  #side(axes: Axes, on: 'first' | 'second', frame: Frame, flat: boolean): Side {
    const { plot, from1904 } = this.#spec,
      xStyle = this.#words.style(axes.x.words),
      yStyle = this.#words.style(axes.y.words),
      along = size(!flat, frame),
      up = size(flat, frame)
    const blanks = blanksOf(this.#spec)
    if (plot.kind === 'dots') {
      const dots = plot.series.flatMap((s) =>
          s.keys.flatMap((_, i) => {
            const dot = dotAt(s, i, blanks)
            return typeof dot === 'string' ? [] : [dot]
          }),
        ),
        [one] = plot.series,
        xFormat = formatOf(axes.x.format, one.x.format),
        yFormat = formatOf(axes.y.format, one.y.format)
      const extra = plot.series.flatMap((s) => errorExtent(s.kept, s.y.values))
      const scaled = (axis: Axis, pick: (d: Dot) => number, room: Room): Scale =>
        numberScale(
          axis,
          {
            extent: extentOf(
              dots
                .map(pick)
                .concat(axis === axes.y ? extra : [])
                .filter((v) => axis.log === undefined || v > 0),
            ),
            percent: false,
            apart: true,
          },
          room,
        )
      const across = scaled(axes.x, (d) => d.x, this.#room(axes.x, true, along, xStyle, xFormat)),
        scale = scaled(axes.y, (d) => d.y, this.#room(axes.y, false, up, yStyle, yFormat))
      const x = this.#number(axes.x, across, true, along, xStyle, xFormat, this.#stands(axes.x, scale), axes.y),
        y = this.#number(axes.y, scale, false, up, yStyle, yFormat, this.#stands(axes.y, across), axes.x)
      return { categories: undefined, across, scale, x, y }
    }
    if (plot.kind !== 'axes') throw new Error('This kind has no axes')
    const percent = isPercent(plot, on),
      own = plot.groups.find((g) => g.on === on)?.series[0].values.format,
      format = percent && axes.y.format?.linked !== false ? '0%' : formatOf(axes.y.format, own)
    const scale = numberScale(
        axes.y,
        { extent: valueExtent(plot, on, axes.y.log !== undefined, blanks), percent, apart: false },
        this.#room(axes.y, flat, up, yStyle, format),
      ),
      line = this.#line(xStyle),
      categories = categoriesOf(
        this.#spec,
        axes,
        plot.rows.keys.length,
        flat ? along / line : along / (xStyle.size * 4),
      )
    const stands = this.#stands(axes.x, scale),
      depth = size(flat, this.#whole) * (flat ? 0.4 : 0.3)
    const hidden =
      axes.x.hidden || axes.x.labels === 'none' || (this.#spec.table !== undefined && on === 'first' && !flat)
    const band = hidden
      ? noBand
      : categoryBand(
          {
            axis: axes.x,
            categories,
            labels: plot.rows.labels,
            format: axes.x.format,
            from1904,
            horizontal: !flat,
            length: along,
            deepest: depth,
          },
          this.#words,
          xStyle,
        )
    const crossing = axes.y.crosses,
      at =
        typeof crossing === 'number'
          ? categories.edge(Math.min(categories.count, Math.max(0, crossing - 1)))
          : crossing === 'most'
            ? axes.x.backwards
              ? 0
              : 1
            : categories.edge(0)
    const marks = axes.y.between
      ? Array.from({ length: categories.ticks.length + 1 }, (_, i) => categories.edge(i))
      : categories.ticks.map((t) => t.at)
    const named = this.#axis(axes.x, !flat, marks, [], band, stands, axes.y, xStyle, axes.y.between),
      x =
        named.end === 'low' && named.labelsAt < 0.001 && !hidden && !axes.y.backwards
          ? { ...named, clear: this.#beyond(on, scale, flat, up) }
          : named,
      y = this.#number(axes.y, scale, flat, up, yStyle, format, Math.min(1, Math.max(0, at)), axes.x)
    return { categories, across: undefined, scale, x, y }
  }
  #beyond(on: 'first' | 'second', scale: Scale, flat: boolean, up: number): number {
    const { plot, from1904 } = this.#spec,
      bars =
        plot.kind === 'axes' && !scale.log
          ? plot.groups
              .filter((g) => g.on === on && g.stack === 'none' && (g.kind === 'column' || g.kind === 'bar'))
              .flatMap((g) => g.series)
          : []
    return bars.reduce((most, { labels, values }) => {
      const least = extentOf(values.values.filter((v) => typeof v === 'number'))?.least ?? 0
      if (
        least >= 0 ||
        labels === undefined ||
        labels.gone ||
        labels.shows.length === 0 ||
        (labels.place !== undefined && labels.place !== 'outside_end')
      )
        return most
      const written = this.#words.write(
        shown(least, formatOf(labels.format, values.format), from1904),
        this.#words.style(labels.words),
      )
      return Math.max(most, (flat ? written.width + 4 : written.height + 1) - Math.max(0, scale.place(least)) * up)
    }, 0)
  }
  #room(axis: Axis, horizontal: boolean, length: number, style: WordStyle, format: string): Room {
    const line = this.#line(style),
      tight = line * 0.95,
      text = (v: number): string => shown(v / (axis.unit?.size ?? 1), format, this.#spec.from1904)
    if (!horizontal) return () => Math.max(1, length / tight)
    if ((style.turned ?? 0) !== 0) return () => Math.max(1, length / (line * 1.5))
    if (axis.hidden || axis.labels === 'none') return () => Math.max(1, length / (style.size * 3.6))
    return ({ least, most, every }) =>
      Math.max(
        1,
        length /
          Math.max(
            style.size * 3.6,
            ...[least, least + every, most - every, most].map(
              (v) => this.#words.write(text(v), style).width + style.size,
            ),
          ),
      )
  }
  #stands(axis: Axis, other: Scale): number {
    const { crosses } = axis,
      v =
        crosses === 'most'
          ? other.most
          : crosses === 'least'
            ? other.least
            : crosses === 'auto'
              ? other.log
                ? other.least
                : Math.min(other.most, Math.max(other.least, 0))
              : Math.min(other.most, Math.max(other.least, crosses))
    return Math.min(1, Math.max(0, other.place(v)))
  }
  #number(
    axis: Axis,
    scale: Scale,
    horizontal: boolean,
    length: number,
    style: WordStyle,
    format: string,
    stands: number,
    other: Axis,
  ): DrawnAxis {
    const texts = scale.ticks.map((v) => ({
        at: scale.place(v),
        text: shown(v / (axis.unit?.size ?? 1), format, this.#spec.from1904),
      })),
      band = axis.hidden || axis.labels === 'none' ? noBand : numberBand(texts, horizontal, length, this.#words, style)
    return this.#axis(
      axis,
      horizontal,
      scale.ticks.map(scale.place),
      scale.minor.map(scale.place),
      band,
      stands,
      other,
      style,
      false,
    )
  }
  #axis(
    axis: Axis,
    horizontal: boolean,
    ticks: readonly number[],
    minor: readonly number[],
    band: LabelBand,
    stands: number,
    other: Axis,
    style: WordStyle,
    between: boolean,
  ): DrawnAxis {
    const low = other.backwards ? 1 : 0,
      labelsAt = axis.labels === 'low' ? low : axis.labels === 'high' ? 1 - low : stands,
      end = labelsAt > 0.999 ? 'high' : labelsAt < 0.001 ? 'low' : other.backwards ? 'high' : 'low',
      unit = axis.unit?.label === undefined || axis.hidden ? undefined : this.#words.write(this.#unitText(axis), style)
    return {
      axis,
      horizontal,
      stands,
      ticks,
      minor,
      band,
      end,
      labelsAt,
      clear: 0,
      title: axis.hidden ? undefined : this.title(axis.title, horizontal),
      unit,
      between,
    }
  }
  #unitText(axis: Axis): string {
    const label = axis.unit?.label,
      rich = child(child(label, 'c:tx'), 'c:rich'),
      said =
        rich === undefined
          ? ''
          : elementsOf(rich)
              .flatMap((p) => elementsOf(p))
              .flatMap((r) => elementsOf(r))
              .map((t) => t.children.filter((c) => typeof c === 'string').join(''))
              .join('')
    return said === ''
      ? (unitNames.get(unitWord(axis.unit?.size ?? 1)) ?? `×${shown(axis.unit?.size ?? 1, '#,##0', false)}`)
      : said
  }
  title(title: Title | undefined, horizontal: boolean): DrawnAxis['title'] {
    if (title === undefined) return undefined
    const base = { ...this.#words.base, bold: true },
      style = this.#words.style(title.words, base),
      written =
        title.rich === undefined
          ? this.#words.write(title.text, style)
          : this.#words.rich(title.rich, style, horizontal ? this.#whole.width * 0.8 : this.#whole.height * 0.8),
      own =
        title.rich === undefined
          ? undefined
          : this.#words.style({ name: 'c:txPr', attributes: {}, children: title.rich.children }, style).turned
    return {
      written,
      turn: own ?? style.turned ?? (horizontal ? 0 : -90),
      layout: manual(title.layout, 'c:x') === undefined ? undefined : title.layout,
    }
  }
  #needed({ first, second, frame }: PlotSpace): {
    readonly left: number
    readonly right: number
    readonly top: number
    readonly bottom: number
  } {
    const out = { left: 4, right: 4, top: 4, bottom: 4 }
    for (const a of [first.x, first.y, ...(second === undefined ? [] : [second.x, second.y])]) {
      const depth =
          a.band.depth === 0
            ? 0
            : a.band.depth +
              a.clear +
              gapToLabels +
              (a.axis.marks === 'out' || a.axis.marks === 'cross' ? tickLength : 0),
        length = a.horizontal ? frame.height : frame.width,
        inside = a.end === 'low' ? a.labelsAt * length : (1 - a.labelsAt) * length,
        name = a.horizontal ? (a.end === 'low' ? 'bottom' : 'top') : a.end === 'low' ? 'left' : 'right'
      const title =
          a.title === undefined || a.title.layout !== undefined
            ? 0
            : reach(a.title.written, a.title.turn)[a.horizontal ? 'height' : 'width'] + gapToTitle,
        unit = a.unit === undefined ? 0 : a.unit.height + 2
      out[name] = Math.max(out[name], depth - inside + title + unit)
      const ends = a.band.labels
          .filter((l) => l.at < 0.02 || l.at > 0.98)
          .map((l) => reach(l.written, a.band.turn)[a.horizontal ? 'width' : 'height'] / 2),
        over = Math.max(0, ...ends)
      if (a.horizontal && a.band.turn === 0) {
        out.left = Math.max(out.left, over)
        out.right = Math.max(out.right, over)
      }
      if (!a.horizontal) {
        out.top = Math.max(out.top, over)
        out.bottom = Math.max(out.bottom, over)
      }
    }
    return out
  }
}
const unitWord = (n: number): string => [...builtInUnits].find(([size]) => size === n)?.[1] ?? ''
export const firstFormat = (spec: ChartSpec): string | undefined => linesOf(spec)[0]?.values.format
export const at = (
  { frame, flat }: PlotSpace,
  along: number,
  up: number,
): { readonly x: number; readonly y: number } =>
  flat
    ? { x: frame.x + up * frame.width, y: frame.y + frame.height - along * frame.height }
    : { x: frame.x + along * frame.width, y: frame.y + frame.height - up * frame.height }
