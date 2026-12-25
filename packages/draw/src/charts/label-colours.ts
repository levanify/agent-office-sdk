import { power } from '@office/core'
import { child, type Element } from '@office/ooxml'
import { drawnAs, type Chart } from './chart.ts'
import type { Drawn } from './chart-rules.data.ts'
import { changedSeries } from './change-series-look.ts'
import { labelTints, type Dots, type LabelTint, type Labels, type Line, type PointLabel } from './chart-spec.ts'
import { settled } from './derived.ts'
import { quiet, type House } from './defaults.ts'
import { solid, withWords, type ThemeColour } from './looks.ts'
import { flatFill } from './paint-looks.ts'
import { varyingIn } from './block-tree.ts'
import { looksOf, type Varying } from './point-looks.ts'
import { shadeOf, themeShade, type ChartTheme, type Shade } from './theme-colours.ts'

const level = (hex: string): number => {
  const n = Number.parseInt(hex, 16) / 255
  return n <= 0.04045 ? n / 12.92 : power((n + 0.055) / 1.055, 2.4)
}
const light = (colour: string): number =>
  0.2126 * level(colour.slice(1, 3)) + 0.7152 * level(colour.slice(3, 5)) + 0.0722 * level(colour.slice(5, 7))
const apart = (a: Shade, b: Shade): number => {
  const x = light(a.colour),
    y = light(b.colour)
  return (Math.max(x, y) + 0.05) / (Math.min(x, y) + 0.05)
}
const readable = 3,
  comfortable = 4.5

const chosenColour = (text: Element | undefined): Element | undefined =>
  child(child(child(child(text, 'a:p'), 'a:pPr'), 'a:defRPr'), 'a:solidFill')
const same = (a: unknown, b: unknown): boolean => a === b || JSON.stringify(a) === JSON.stringify(b)
const ownColours = (): readonly ThemeColour[] => [...labelTints.map((theme) => ({ theme })), quiet]
const isOurs = (colour: Element | undefined): boolean =>
  colour === undefined || ownColours().some((c) => same(solid(c), colour))

function isInside({ place }: Labels, drawn: Drawn): boolean {
  switch (drawn) {
    case 'area':
    case 'rings':
    case 'treemap':
    case 'sunburst':
      return true
    case 'line':
    case 'dots':
    case 'radar':
    case 'filled_radar':
    case 'candlestick':
    case 'high_low_close':
      return false
    case 'stacked column':
    case 'stacked bar':
      return place === undefined || place !== 'outside_end'
    case 'column':
    case 'bar':
    case 'bubble':
    case 'pie':
    case 'funnel':
      return place === 'centre' || place === 'inside_end' || place === 'inside_base'
  }
}
type Series = Line | Dots
interface Seen {
  readonly series: Series
  readonly drawn: Drawn
  readonly varied: Varying
  readonly keys: readonly number[]
  readonly asked?: boolean
}
interface Grounds {
  readonly usual: Shade
  readonly points: readonly (readonly [number, Shade])[]
}
function groundsOf({ series, drawn, varied, keys }: Seen, labels: Labels, behind: Shade, theme: ChartTheme): Grounds {
  const box = flatFill(labels.look, theme, undefined)
  if (box !== undefined || !isInside(labels, drawn)) return { usual: box ?? behind, points: [] }
  const looks = looksOf(series, varied, theme),
    fill = (key: number, row: number): Shade => {
      const { look, usual } = looks.point(key, row)
      return flatFill(look, theme, usual) ?? behind
    },
    own = new Set(series.points.map((p) => p.key))
  return {
    usual: flatFill(series.look, theme, looks.usual) ?? behind,
    points: keys.flatMap((key, row) => (varied !== false || own.has(key) ? [[key, fill(key, row)] as const] : [])),
  }
}
function tinted(seen: Seen, labels: Labels, behind: Shade, theme: ChartTheme): Labels {
  const { usual, points } = groundsOf(seen, labels, behind, theme),
    now = chosenColour(labels.words),
    inside = isInside(labels, seen.drawn),
    can = (tint: LabelTint, ground: Shade): boolean =>
      apart(themeShade(tint === 'light1' ? 'bg1' : 'tx1', theme), ground) >= readable
  const others = labels.points.filter((p) => p.gone === true || p.tint === undefined),
    written = now === undefined ? (inside ? undefined : shadeOf(solid(quiet), theme)) : shadeOf(now, theme),
    kept = (ground: Shade): boolean => written !== undefined && apart(written, ground) >= comfortable
  const grounds = points.length === 0 || seen.varied === false ? [usual] : points.map(([, shade]) => shade),
    best = (ground: Shade): LabelTint => (can('light1', ground) ? 'light1' : 'dark1'),
    keeps = grounds.some(kept) && grounds.filter(kept).length * 2 >= grounds.length
  const main = grounds.filter((g) => best(g) === 'light1').length * 2 >= grounds.length ? 'light1' : 'dark1',
    taken = new Set(others.map((p) => p.key))
  const tints = points.flatMap(([key, shade]): readonly PointLabel[] =>
    taken.has(key) || (keeps ? kept(shade) : best(shade) === main) ? [] : [{ key, tint: best(shade) }],
  )
  return {
    ...labels,
    words: keeps ? labels.words : withWords(labels.words, { colour: { theme: main } }),
    points: [...others, ...tints],
  }
}

function seenIn({ spec: { plot } }: Chart): readonly Seen[] {
  switch (plot.kind) {
    case 'axes':
      return plot.groups.flatMap((g) =>
        g.series.map((series) => ({
          series,
          drawn: drawnAs(g),
          varied: g.varied && g.series.length === 1,
          keys: plot.rows.keys,
        })),
      )
    case 'dots':
      return plot.series.map((series) => ({
        series,
        drawn: plot.sized ? 'bubble' : 'dots',
        varied: false,
        keys: series.keys,
      }))
    case 'pie':
      return [{ series: plot.shown, drawn: 'pie', varied: plot.varied, keys: plot.rows.keys }]
    case 'rings':
      return plot.series.map((series) => ({ series, drawn: 'rings', varied: plot.varied, keys: plot.rows.keys }))
    case 'blocks':
      return plot.series.map((series) => ({
        series,
        drawn: plot.drawn,
        varied: varyingIn(plot),
        keys: plot.rows.keys,
      }))
  }
}
export function withReadableLabels(next: Chart, before: Chart | undefined, house: House): Chart {
  const olds = new Map(before === undefined ? [] : seenIn(before).map((s) => [s.series.number, s])),
    background = before !== undefined && !same(before.spec.look, next.spec.look)
  const changed = seenIn(next).flatMap((seen): readonly Seen[] => {
    const {
        series: { labels, look, points },
        drawn,
        keys,
        varied,
      } = seen,
      old = olds.get(seen.series.number),
      was = old?.series.labels
    if (labels === undefined || labels.gone || (labels.shows.length === 0 && labels.cells === undefined)) return []
    if (
      !background &&
      old !== undefined &&
      same(was, labels) &&
      same(old.series.look, look) &&
      same(old.series.points, points) &&
      old.drawn === drawn &&
      (varied === false || same(old.keys, keys))
    )
      return []
    const colour = chosenColour(labels.words),
      given =
        colour !== undefined &&
        before !== undefined &&
        old !== undefined &&
        !same(chosenColour(was?.words), colour) &&
        old.drawn === drawn
    return given || !isOurs(colour) ? [] : [{ ...seen, asked: labels.place === 'best' && was?.place !== 'best' }]
  })
  if (changed.length === 0) return next
  const theme = house.theme(),
    behind = flatFill(next.spec.look, theme, undefined) ?? themeShade('bg1', theme)
  const plot = changed.reduce(
    (spec, seen) => ({
      ...spec,
      plot: changedSeries(spec, seen.series.number, (s) =>
        s.labels === undefined
          ? s
          : {
              ...s,
              labels: tinted(
                seen,
                seen.asked === true ? { ...s.labels, place: 'outside_end' } : s.labels,
                behind,
                theme,
              ),
            },
      ),
    }),
    next.spec,
  )
  const done = settled(plot)
  return 'spec' in done ? done : next
}
