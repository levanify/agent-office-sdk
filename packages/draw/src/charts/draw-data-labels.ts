import { child, childrenOf, textOf, flagAt, type Element } from '@office/ooxml'
import type { Frame, Instruction } from '../model/drawing.ts'
import { rectangle } from '../text/draw-line.ts'
import { isOn, valueOf } from './assembled.ts'
import { contentWords, placeWords, uris } from './chart-rules.data.ts'
import type { Data, Dots, Labels, Line, PointLabel } from './chart-spec.ts'
import { extensionIn } from './extensions.ts'
import { readCellTexts } from './read-labels.ts'
import { formatAt, formatOf, shown } from './formats-of-values.ts'
import type { ChartWords, Side, WordStyle, Written } from './chart-words.ts'
import type { LookPainter } from './paint-looks.ts'
import { withWords } from './looks.ts'
import { manual } from './plot-space.ts'

export function labelPosition(all: Labels, own: PointLabel | undefined, usual: string): string {
  const parts = own === undefined || own.gone === true || own.tint !== undefined ? undefined : own.parts
  return (
    valueOf(parts === undefined ? undefined : { name: 'c:dLbl', attributes: {}, children: parts }, 'c:dLblPos') ??
    (all.place === undefined ? undefined : placeWords.get(all.place)) ??
    usual
  )
}

export interface Asked {
  readonly barEdge?: boolean
  readonly mirrored?: { readonly x: boolean; readonly y: boolean }
  readonly x: number
  readonly y: number
  readonly across: Side
  readonly down: Side
}
export interface Labelled {
  readonly series: Line | Dots
  readonly name: string
  readonly key: number
  readonly row: number
  readonly category: string
  readonly value: Data
  readonly unit?: number | undefined
  readonly blank?: number | undefined
  readonly size?: Data | undefined
  readonly share?: number | undefined
  readonly place: (place: string) => Asked
  readonly usual: string
  readonly colour?: string | undefined
}
export interface ReadyLabel {
  readonly written: Written
  readonly at: Asked
  readonly look: Element | undefined
  readonly turn: number
  readonly moved: boolean
  readonly place: string
}

export function alignedLabels(
  items: readonly { readonly row: number; readonly label: ReadyLabel }[],
): readonly ReadyLabel[] {
  const starts = new Map<number, number>(),
    ends = new Map<number, number>()
  for (const { row, label } of items) {
    if (label.moved || label.place !== 'outEnd') continue
    const { across, down, x, y } = label.at,
      vertical = across === 'middle',
      side = vertical ? down : across,
      anchor = vertical ? y : x
    if (side === 'start') starts.set(row, Math.max(anchor, starts.get(row) ?? anchor))
    else ends.set(row, Math.min(anchor, ends.get(row) ?? anchor))
  }
  return items.map(({ row, label }) => {
    if (label.moved || label.place !== 'outEnd') return label
    const { at } = label,
      vertical = at.across === 'middle',
      side = vertical ? at.down : at.across,
      anchor = (side === 'start' ? starts : ends).get(row)
    return anchor === undefined ? label : { ...label, at: vertical ? { ...at, y: anchor } : { ...at, x: anchor } }
  })
}

export class LabelPainter {
  readonly #words: ChartWords
  readonly #looks: LookPainter
  readonly #whole: Frame
  readonly #from1904: boolean
  readonly #byKey = new WeakMap<readonly PointLabel[], ReadonlyMap<number, PointLabel>>()
  constructor(words: ChartWords, looks: LookPainter, whole: Frame, from1904: boolean) {
    this.#words = words
    this.#looks = looks
    this.#whole = whole
    this.#from1904 = from1904
  }
  #pointLabel(points: readonly PointLabel[], key: number): PointLabel | undefined {
    const known = this.#byKey.get(points) ?? new Map(points.toReversed().map((point) => [point.key, point]))
    this.#byKey.set(points, known)
    return known.get(key)
  }
  ready(p: Labelled, all: Labels | undefined): ReadyLabel | undefined {
    if (all === undefined) return undefined
    const own = this.#pointLabel(all.points, p.key),
      tint = own?.gone === true ? undefined : own?.tint,
      point = own === undefined || own.gone === true || own.tint !== undefined ? undefined : own,
      parts = point?.parts,
      part = (name: string): Element | undefined => parts?.find((e) => e.name === name)
    if (own?.gone === true || (parts === undefined && all.gone)) return undefined
    const shows =
        parts === undefined
          ? new Set<string>(all.shows)
          : new Set(
              [...contentWords]
                .filter(([, name]) => {
                  const setting = part(name)
                  return setting !== undefined && (flagAt(setting, 'val') ?? true)
                })
                .map(([content]) => content),
            ),
      format = part('c:numFmt'),
      look = part('c:spPr') ?? all.look,
      separator = part('c:separator')
    const code =
        format === undefined
          ? all.format
          : { code: format.attributes['formatCode'] ?? 'General', linked: flagAt(format, 'sourceLinked') ?? true },
      linked = formatAt(p.value, p.row),
      raw = p.value.values[p.row] ?? p.blank ?? null,
      value = shown(
        typeof raw === 'number' && p.unit !== undefined && p.unit > 0 ? raw / p.unit : raw,
        formatOf(code, linked),
        this.#from1904,
      ),
      percentCode = code === undefined || code.linked || !code.code.includes('%') ? '0%' : code.code
    const said: Readonly<Record<string, string>> = {
      series: p.name,
      category: p.category,
      value,
      percent: p.share === undefined ? '' : shown(p.share, percentCode, this.#from1904),
      size: shown(
        p.size?.values[p.row] ?? null,
        formatOf(code, p.size === undefined ? undefined : formatAt(p.size, p.row)),
        this.#from1904,
      ),
    }
    const ref = child(part('c:tx'), 'c:strRef')
    const cached = childrenOf(child(ref, 'c:strCache'), 'c:pt').find((e) => e.attributes['idx'] === '0')
    const caption = child(cached, 'c:v')
    const range =
      parts === undefined
        ? all.cells !== undefined
        : point?.inheritText === true || isOn(extensionIn(parts, uris.labels), 'c15:showDataLabelsRange') === true
    const cells = all.cells ?? (range ? readCellTexts(p.series.kept.find((e) => e.name === 'c:extLst')) : undefined),
      cell = cells?.texts[p.row] ?? ''
    if (
      (ref !== undefined && caption === undefined) ||
      (range && (cells === undefined || (cells.from !== undefined && p.row >= cells.texts.length)))
    )
      this.#looks.note('A linked chart caption has no cached text')
    const texts =
      ref !== undefined
        ? caption === undefined
          ? []
          : [textOf(caption)]
        : [
            ...(range ? [cell] : []),
            ...['series', 'category', 'value', 'percent', 'size'].filter((c) => shows.has(c)).map((c) => said[c] ?? ''),
          ].filter((t) => t !== '')
    const rich = child(part('c:tx'), 'c:rich'),
      base = p.colour === undefined ? this.#words.base : { ...this.#words.base, colour: p.colour },
      style = this.#words.style(
        part('c:txPr') ?? (tint === undefined ? all.words : withWords(all.words, { colour: { theme: tint } })),
        base,
      )
    if (rich === undefined && texts.length === 0) return undefined
    const field = (type: string, before: string): string =>
      type === 'CELLRANGE'
        ? cell
        : type === 'VALUE' || type === 'YVALUE'
          ? value
          : type === 'CATEGORYNAME' || type === 'XVALUE'
            ? p.category
            : type === 'SERIESNAME'
              ? p.name
              : type === 'PERCENTAGE'
                ? (said['percent'] ?? '')
                : before
    const written =
      rich === undefined
        ? this.#wrapped(
            texts.join(
              separator === undefined
                ? (all.separator ?? ', ')
                : separator.children.filter((c) => typeof c === 'string').join(''),
            ),
            style,
          )
        : this.#words.rich(rich, style, this.#whole.width / 3, field)
    const placed = labelPosition(all, own, p.usual),
      usual = p.place(placed),
      layout = part('c:layout'),
      dx = manual(layout, 'c:x'),
      dy = manual(layout, 'c:y')
    const edge = usual.barEdge === true && dx === undefined && dy === undefined && (style.turned ?? 0) === 0
    const x =
      edge && usual.across !== 'middle'
        ? Math.max(
            this.#whole.x + 3 + (usual.across === 'end' ? written.width : 0),
            Math.min(usual.x, this.#whole.x + this.#whole.width - 3 - (usual.across === 'start' ? written.width : 0)),
          )
        : usual.x
    const y =
      edge && usual.down !== 'middle'
        ? Math.max(
            this.#whole.y + 2 + (usual.down === 'end' ? written.height : 0),
            Math.min(usual.y, this.#whole.y + this.#whole.height - 2 - (usual.down === 'start' ? written.height : 0)),
          )
        : usual.y
    return {
      written,
      look,
      turn: style.turned ?? 0,
      at: {
        ...usual,
        x: x + (dx ?? 0) * this.#whole.width * (usual.mirrored?.x === true ? -1 : 1),
        y: y + (dy ?? 0) * this.#whole.height * (usual.mirrored?.y === true ? -1 : 1),
      },
      moved: dx !== undefined || dy !== undefined,
      place: placed,
    }
  }
  #wrapped(text: string, style: WordStyle): Written {
    const whole = this.#words.write(text, style),
      limit = this.#whole.width / 4
    return whole.width <= limit
      ? whole
      : this.#words.write(
          text,
          style,
          text.split(/\s+/).reduce((most, word) => Math.max(most, this.#words.write(word, style).width + 0.01), limit),
        )
  }
  draw({ written, at, look, turn }: ReadyLabel): readonly Instruction[] {
    const left =
        at.across === 'start' ? at.x : at.across === 'middle' ? at.x - written.width / 2 : at.x - written.width,
      top = at.down === 'start' ? at.y : at.down === 'middle' ? at.y - written.height / 2 : at.y - written.height,
      frame = { x: left - 3, y: top - 1, width: written.width + 6, height: written.height + 2 }
    return [
      ...(look === undefined || turn !== 0
        ? []
        : this.#looks.shape(rectangle(frame.x, frame.y, frame.width, frame.height), frame, look, {})),
      ...this.#words.put(written, at.x, at.y, at.across, at.down, turn),
    ]
  }
}
