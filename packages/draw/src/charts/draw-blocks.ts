import { attribute, child, childrenOf, type Element } from '@office/ooxml'
import type { Frame, Instruction } from '../model/drawing.ts'
import { rectangle } from '../text/draw-line.ts'
import { blocksOf, depthOf, pathsOf, varyingIn, type Block } from './block-tree.ts'
import { groupLooks } from './block-marks.ts'
import type { ChartSpec, Labels, Line, Plot } from './chart-spec.ts'
import { formatAt } from './formats-of-values.ts'
import type { ChartWords, WordStyle } from './chart-words.ts'
import { numberAt } from './chart-scales.ts'
import { quiet } from './defaults.ts'
import { barLabel, type Mark } from './draw-bars.ts'
import type { LabelPainter, ReadyLabel } from './draw-data-labels.ts'
import { slicePath, type Arc } from './draw-pies.ts'
import { largest } from './largest.ts'
import { withWords } from './looks.ts'
import { flatFill, type LookPainter } from './paint-looks.ts'
import { looksOf, type PointLook, type SeriesLooks } from './point-looks.ts'
import { squared } from './squared-areas.ts'
import { cosine, sine } from '../layout/turning.ts'
import { isDark, themeShade } from './theme-colours.ts'

type Blocks = Extract<Plot, { readonly kind: 'blocks' }>
export interface BlockPens {
  readonly words: ChartWords
  readonly looks: LookPainter
  readonly labels: LabelPainter
}
export interface DrawnBlocks {
  readonly instructions: readonly Instruction[]
  readonly marks: readonly Mark[]
}
const pad = 3,
  widestLabels = 0.4
interface Named {
  readonly name: string
  readonly value: number
  readonly row?: number | undefined
}

class BlockDrawing {
  readonly #plot: Blocks
  readonly #line: Line
  readonly #pens: BlockPens
  readonly #painted: SeriesLooks
  readonly #groups: (level: number) => SeriesLooks
  readonly #paths: readonly (readonly string[])[]
  constructor(plot: Blocks, pens: BlockPens) {
    this.#plot = plot
    this.#line = plot.series[0]
    this.#pens = pens
    this.#paths = plot.drawn === 'funnel' ? pathsOf(plot.rows) : []
    this.#painted = looksOf(this.#line, varyingIn(plot), pens.looks.theme)
    this.#groups = groupLooks(this.#painted, this.#line)
  }
  #look(row: number, group?: number): PointLook {
    const painted = group === undefined ? this.#painted : this.#groups(group)
    return painted.point(this.#plot.rows.keys[row] ?? row, row)
  }
  #filled(path: string, frame: Frame, row: number, group?: number): readonly Instruction[] {
    const { look, usual } = this.#look(row, group)
    return this.#pens.looks.shape(path, frame, look, { fill: usual })
  }
  #label(
    { name, value, row }: Named,
    from: number,
    own: Labels | undefined,
    dark: boolean,
    group?: number,
  ): ReadyLabel | undefined {
    const { look, usual } = this.#look(from, group),
      { theme } = this.#pens.looks,
      fill = dark ? undefined : flatFill(look, theme, usual),
      first = row === undefined ? own?.points.find((p) => p.key === (this.#plot.rows.keys[from] ?? from)) : undefined,
      tint = first === undefined || first.gone === true ? undefined : first.tint
    return this.#pens.labels.ready(
      {
        series: this.#line,
        name: this.#line.name?.text ?? '',
        key: row === undefined ? -1 : (this.#plot.rows.keys[row] ?? row),
        row: row ?? -1,
        category: name,
        value: { format: formatAt(this.#line.values, from), values: row === undefined ? [] : this.#line.values.values },
        blank: value,
        usual: 'ctr',
        colour: fill !== undefined && isDark(fill.colour) ? themeShade('bg1', theme).colour : undefined,
        place: () => ({ x: 0, y: 0, across: 'start', down: 'start' }),
      },
      own === undefined || tint === undefined
        ? own
        : { ...own, words: withWords(own.words, { colour: { theme: tint } }) },
    )
  }
  #mark(row: number, region: Mark['region']): Mark {
    return {
      series: this.#line.number,
      row,
      usual: 'ctr',
      place: () => ({ x: 0, y: 0, across: 'middle', down: 'middle' }),
      ...(region === undefined ? {} : { region }),
    }
  }

  funnel(area: Frame): DrawnBlocks {
    const { rows, shell } = this.#plot,
      instructions: Instruction[] = [],
      marks: Mark[] = [],
      axis = rowAxis(shell),
      values = rows.keys.map((_, row) => numberAt(this.#line.values, row) ?? 0),
      most = largest(values),
      slot = area.height / Math.max(1, rows.keys.length),
      high = slot / (1 + axis.gap),
      { words, labels } = this.#pens,
      style: WordStyle = words.style(axis.words),
      names = axis.shown
        ? this.#paths.map((path) => words.write(path.join(' '), style, area.width * widestLabels, 'right'))
        : [],
      aside = names.length === 0 ? 0 : largest(names.map((n) => n.width)) + 2 * pad,
      room = { ...area, x: area.x + aside, width: area.width - aside }
    for (const [row, value] of values.entries()) {
      const wide = most === 0 ? 0 : (room.width * value) / most,
        middle = area.y + slot * (row + 0.5),
        frame = { x: room.x + (room.width - wide) / 2, y: middle - high / 2, width: wide, height: high },
        name = names[row]
      if (name !== undefined && name.height <= slot)
        instructions.push(...words.put(name, room.x - pad, middle, 'end', 'middle'))
      if (wide <= 0) continue
      instructions.push(...this.#filled(rectangle(frame.x, frame.y, frame.width, frame.height), frame, row))
      marks.push(this.#mark(row, frame))
      const inside = this.#label({ name: this.#paths[row]?.at(-1) ?? '', value, row }, row, this.#line.labels, false)
      if (inside === undefined || inside.written.height > slot) continue
      const fits = inside.written.width + 2 * pad <= wide,
        place = fits ? inside.place : 'outEnd',
        shown = place === 'outEnd' ? this.#beside(row, value) : inside,
        at = barLabel(frame, true, true, place),
        end = at.across === 'middle' ? at.x + inside.written.width / 2 : at.x + inside.written.width
      if (shown !== undefined && end <= area.x + area.width + pad) instructions.push(...labels.draw({ ...shown, at }))
    }
    return { instructions, marks }
  }
  #beside(row: number, value: number): ReadyLabel | undefined {
    const { labels } = this.#line,
      own = labels?.look === undefined && labels !== undefined
    return this.#label(
      { name: this.#paths[row]?.at(-1) ?? '', value, row },
      row,
      own ? { ...labels, words: withWords(labels.words, { colour: quiet }) } : labels,
      true,
    )
  }

  treemap(area: Frame): DrawnBlocks {
    const marks: Mark[] = [],
      tiles: Instruction[] = [],
      texts: Instruction[] = [],
      { labels } = this.#pens,
      grouped = parentLabels(this.#plot.shell) !== 'none',
      place = (blocks: readonly Block[], room: Frame, taken: Frame | undefined, top: boolean): void => {
        for (const { block, frame } of squared(blocks, room)) {
          if (block.row === undefined) {
            place(block.inside, frame, top && grouped ? heading(block, frame) : taken, false)
            continue
          }
          tiles.push(...this.#filled(rectangle(frame.x, frame.y, frame.width, frame.height), frame, block.row))
          marks.push(this.#mark(block.row, frame))
          const label = this.#label(block, block.row, this.#line.labels, false),
            put = label === undefined ? undefined : cornerOf(label, frame, taken)
          if (label !== undefined && put !== undefined)
            texts.push(...labels.draw({ ...label, at: { ...put, across: 'start', down: 'start' } }))
        }
      },
      heading = (block: Block, frame: Frame): Frame | undefined => {
        const own = this.#line.labels,
          label =
            own === undefined
              ? undefined
              : this.#label(
                  block,
                  block.firstRow,
                  { ...own, shows: ['category'], words: withWords(own.words, { bold: true }) },
                  false,
                  0,
                ),
          put = label === undefined ? undefined : cornerOf({ ...label, place: 'inEnd' }, frame, undefined)
        if (label === undefined || put === undefined) return undefined
        texts.push(...labels.draw({ ...label, at: { ...put, across: 'start', down: 'start' } }))
        return { ...put, width: label.written.width, height: label.written.height }
      }
    place(blocksOf(this.#plot), area, undefined, true)
    return { instructions: [...tiles, ...texts], marks }
  }

  sunburst(area: Frame): DrawnBlocks {
    const blocks = blocksOf(this.#plot),
      radius = Math.min(area.width, area.height) / 2,
      ring = radius / (depthOf(blocks) + 0.5),
      centre = { x: area.x + area.width / 2, y: area.y + area.height / 2 },
      box = { x: centre.x - radius, y: centre.y - radius, width: 2 * radius, height: 2 * radius },
      whole = blocks.reduce((sum, b) => sum + b.value, 0),
      marks: Mark[] = [],
      arcs: Instruction[] = [],
      texts: Instruction[] = []
    const place = (list: readonly Block[], start: number, level: number): void => {
      let from = start
      for (const block of list) {
        const group = block.row === undefined ? level : undefined,
          sweep = (block.value / whole) * 360,
          arc: Arc = { ...centre, inner: ring * (level + 0.5), outer: ring * (level + 1.5), from, sweep }
        arcs.push(...this.#filled(slicePath(arc), box, block.firstRow, group))
        if (block.row !== undefined)
          marks.push(this.#mark(block.row, { ...centre, radius: arc.outer, sector: { inner: arc.inner, from, sweep } }))
        const label = this.#label(block, block.firstRow, this.#line.labels, false, group),
          shown = label === undefined ? undefined : onArc(label, arc)
        if (shown !== undefined) texts.push(...this.#pens.labels.draw(shown))
        place(block.inside, from, level + 1)
        from += sweep
      }
    }
    place(blocks, 0, 0)
    return { instructions: [...arcs, ...texts], marks }
  }
}

interface RowAxis {
  readonly shown: boolean
  readonly gap: number
  readonly words: Element | undefined
}
const said = (e: Element | undefined, name: string): boolean => ['1', 'true'].includes(attribute(e, name) ?? '')
function rowAxis(shell: Element): RowAxis {
  const axis = childrenOf(child(child(shell, 'cx:chart'), 'cx:plotArea'), 'cx:axis').find(
      (a) => child(a, 'cx:catScaling') !== undefined,
    ),
    gap = Number(attribute(child(axis, 'cx:catScaling'), 'gapWidth') ?? 0.06),
    text = child(axis, 'cx:txPr')
  return {
    shown: axis !== undefined && !said(axis, 'hidden') && child(axis, 'cx:tickLabels') !== undefined,
    gap: Number.isFinite(gap) && gap >= 0 ? Math.min(5, gap) : 0.06,
    words: text === undefined ? undefined : { ...text, name: 'c:txPr' },
  }
}
function parentLabels(shell: Element): string {
  const series = child(child(child(child(shell, 'cx:chart'), 'cx:plotArea'), 'cx:plotAreaRegion'), 'cx:series')
  return attribute(child(child(series, 'cx:layoutPr'), 'cx:parentLabelLayout'), 'val') ?? 'overlapping'
}
const meets = (a: Frame, b: Frame): boolean =>
  a.x < b.x + b.width && b.x < a.x + a.width && a.y < b.y + b.height && b.y < a.y + a.height
function cornerOf(
  { written: { width, height }, place }: ReadyLabel,
  tile: Frame,
  taken: Frame | undefined,
): { readonly x: number; readonly y: number } | undefined {
  const centred = place === 'ctr',
    x = centred ? tile.x + (tile.width - width) / 2 : tile.x + pad,
    y = centred
      ? tile.y + (tile.height - height) / 2
      : place === 'inBase'
        ? tile.y + tile.height - height - pad
        : tile.y + pad,
    clear = taken === undefined || !meets({ x, y, width, height }, taken),
    top = clear ? y : taken.y + taken.height + 1
  return width + 2 * pad <= tile.width && height + 2 * pad <= tile.height && top + height + pad <= tile.y + tile.height
    ? { x, y: top }
    : undefined
}
function onArc(label: ReadyLabel, { x, y, inner, outer, from, sweep }: Arc): ReadyLabel | undefined {
  const { width, height } = label.written,
    middle = from + sweep / 2 - 90,
    radius = (inner + outer) / 2,
    centre = { x: x + cosine(middle) * radius, y: y + sine(middle) * radius },
    at = { ...centre, across: 'middle', down: 'middle' } as const,
    within = [-1, 1].every((h) =>
      [-1, 0, 1].every((v) => {
        const dx = centre.x + (h * width) / 2 - x,
          dy = centre.y + (v * height) / 2 - y,
          away = Math.sqrt(dx * dx + dy * dy),
          along = (dx * cosine(middle) + dy * sine(middle)) / away
        return away >= inner && away <= outer && (sweep >= 360 || along >= cosine(Math.min(180, sweep / 2)))
      }),
    )
  if (within) return { ...label, at }
  const long = sweep >= 180 ? 2 * inner : 2 * inner * sine(sweep / 2)
  if (width + 2 * pad > outer - inner || height > long) return undefined
  const turn = ((((middle + 90) % 180) + 180) % 180) - 90
  return { ...label, at, turn }
}
export function drawBlocks(spec: ChartSpec, plot: Blocks, area: Frame, pens: BlockPens): DrawnBlocks {
  const drawing = new BlockDrawing(plot, pens),
    behind = pens.looks.shape(rectangle(area.x, area.y, area.width, area.height), area, spec.plotLook, {}),
    drawn =
      plot.drawn === 'funnel'
        ? drawing.funnel(area)
        : plot.drawn === 'treemap'
          ? drawing.treemap(area)
          : drawing.sunburst(area)
  if (plot.drawn === 'treemap' && parentLabels(plot.shell) === 'banner')
    pens.looks.note('Group names stand on the areas, not in a bar above them')
  return { instructions: [...behind, ...drawn.instructions], marks: drawn.marks }
}
