import { child, element, elementsOf, withChildren, type Element } from '@office/ooxml'
import { orderOf, standsOnce, valueOf } from './assembled.ts'
import type { Drawn, KindRule } from './chart-rules.data.ts'
import { kindRules } from './chart-rules.data.ts'
import {
  groupKinds,
  isStock,
  type Dots,
  type GroupKind,
  type Labels,
  type Line,
  type PointStyle,
} from './chart-spec.ts'
import { noMarker, ownColours, seriesKept, seriesLook } from './defaults.ts'
import { pulled, put } from './assembled.ts'
import { solid, type Colour } from './looks.ts'

const colourIn = (fill: Element | undefined): Element | undefined => {
  const inside = fill === undefined ? undefined : elementsOf(fill)[0]
  return fill?.name === 'a:solidFill' ? inside : undefined
}
export const fillColour = (look: Element | undefined): Element | undefined => colourIn(child(look, 'a:solidFill'))
export const lineColour = (look: Element | undefined): Element | undefined =>
  colourIn(child(child(look, 'a:ln'), 'a:solidFill'))
const byLine = (drawn: Drawn): boolean => kindRules[drawn].stroked
export function mainColour(look: Element | undefined, marker: Element | undefined, drawn: Drawn): Element | undefined {
  if (isStock(drawn)) return undefined
  return byLine(drawn)
    ? (lineColour(look) ?? fillColour(child(marker, 'c:spPr')))
    : drawn === 'dots'
      ? (fillColour(child(marker, 'c:spPr')) ?? lineColour(look))
      : fillColour(look)
}
const filledWith = (colour: Element): Element => element('a:solidFill', {}, [colour])
export function unpainted(look: Element | undefined, drawn: Drawn): Element {
  const own = look ?? element('c:spPr'),
    nothing = element('a:noFill')
  return byLine(drawn)
    ? put('c:spPr', own, put('a:ln', child(own, 'a:ln') ?? element('a:ln'), nothing))
    : put('c:spPr', own, nothing)
}
export function paintedWith(look: Element | undefined, colour: Element, drawn: Drawn): Element {
  const own = look ?? element('c:spPr')
  return byLine(drawn)
    ? put(
        'c:spPr',
        own,
        put('a:ln', child(own, 'a:ln') ?? element('a:ln', { w: 28_575, cap: 'rnd' }), filledWith(colour)),
      )
    : put('c:spPr', own, filledWith(colour))
}
export const markerPainted = (marker: Element | undefined, colour: Element): Element | undefined => {
  const look = child(marker, 'c:spPr')
  return marker === undefined || look === undefined
    ? marker
    : put('c:marker', marker, put('c:spPr', look, filledWith(colour)))
}
export const asColourElement = (c: Colour): Element =>
  elementsOf(solid(c))[0] ?? element('a:srgbClr', { val: '000000' })

export function labelsFor(labels: Labels | undefined, rule: KindRule): Labels | undefined {
  if (labels === undefined) return undefined
  const shows = labels.shows.filter((s) => rule.shows.includes(s)),
    lost = labels.shows.length > 0 && shows.length === 0
  const place = labels.place === undefined || rule.places.includes(labels.place) ? labels.place : rule.usual
  const points = labels.points.map((p) =>
    p.gone === true || p.tint !== undefined ? p : { key: p.key, parts: p.parts.filter((e) => e.name !== 'c:dLblPos') },
  )
  return { ...labels, shows: lost ? ['value'] : shows, place, points }
}
const losable: ReadonlySet<string> = new Set(['c:trendline', 'c:errBars'])
function keptFor(kept: readonly Element[], drawn: Drawn): readonly Element[] {
  const { series } = kindRules[drawn],
    allowed = new Set(orderOf(series)),
    upright = kept.find((k) => k.name === 'c:errBars' && valueOf(k, 'c:errDir') !== 'x')
  return kept.filter(
    (k) => allowed.has(k.name) && (k.name !== 'c:errBars' || !standsOnce(series, k.name) || k === upright),
  )
}
export const lostPieces = (s: Line | Dots, drawn: Drawn): readonly string[] => {
  const stays = keptFor(s.kept, drawn),
    lost = s.kept
      .filter((k) => losable.has(k.name) && !stays.includes(k))
      .map((k) => (k.name === 'c:trendline' ? 'a trend line' : 'error bars'))
  return drawn !== 'line' && 'lineBlanks' in s && s.lineBlanks !== undefined
    ? [...lost, 'the missing-value setting of a line']
    : lost
}

function pointsFor(points: readonly PointStyle[], from: Drawn, to: Drawn): readonly PointStyle[] {
  return points.flatMap((p): readonly PointStyle[] => {
    const look = p.parts.find((e) => e.name === 'c:spPr'),
      marker = p.parts.find((e) => e.name === 'c:marker'),
      colour =
        mainColour(look, marker, from) ?? fillColour(look) ?? lineColour(look) ?? fillColour(child(marker, 'c:spPr'))
    if (colour === undefined) return []
    const spPr = byLine(to) || to === 'dots' ? undefined : element('c:spPr', {}, [filledWith(colour)])
    const dot =
      byLine(to) || to === 'dots'
        ? element('c:marker', {}, [
            element('c:symbol', { val: 'circle' }),
            element('c:size', { val: 7 }),
            element('c:spPr', {}, [filledWith(colour)]),
          ])
        : undefined
    return [{ key: p.key, parts: [dot, spPr].filter((e) => e !== undefined) }]
  })
}
type Styled = Omit<Line, 'values' | 'ownLabels'>
const hidesColour = (drawn: Drawn): boolean => ownColours.has(drawn) || isStock(drawn)
const plainKind = (drawn: Drawn): GroupKind | undefined =>
  groupKinds.find(
    (kind) => kind === drawn || (kind === 'column' && kindRules[drawn].series === kindRules.column.series),
  )
export function asItWas<S extends Styled>(s: S, drawn: Drawn): { readonly s: S; readonly drawn: Drawn } {
  const { before } = s,
    plain = seriesLook(drawn, s.number)
  return before === undefined || !hidesColour(drawn) || JSON.stringify(s.look) !== JSON.stringify(plain)
    ? { s, drawn }
    : {
        drawn: before.drawn,
        s: { ...s, look: before.look, marker: before.marker, smooth: before.smooth, before: undefined },
      }
}
export function styledFor<S extends Styled>(said: S, drawn: Drawn, to: Drawn): S {
  const { s, drawn: from } = hidesColour(to) ? { s: said, drawn } : asItWas(said, drawn),
    kind = hidesColour(to) && !hidesColour(from) ? plainKind(from) : undefined
  return {
    ...dressedFor(s, from, to),
    before:
      kind === undefined
        ? hidesColour(to)
          ? s.before
          : undefined
        : { drawn: kind, look: s.look, marker: s.marker, smooth: s.smooth },
  }
}
const alongBars = (kept: readonly Element[], to: Drawn): readonly Element[] =>
  to !== 'bar'
    ? kept
    : kept.map((k) => (k.name === 'c:errBars' && valueOf(k, 'c:errDir') === 'y' ? withoutParts(k, 'c:errDir') : k))
function dressedFor<S extends Styled>(s: S, from: Drawn, to: Drawn): S {
  const before = kindRules[from],
    rule = kindRules[to]
  if (before.series === rule.series && isStock(from) === isStock(to))
    return { ...s, labels: labelsFor(s.labels, rule), kept: alongBars(s.kept, to) }
  const colour = mainColour(s.look, s.marker, from),
    plain = seriesLook(to, s.number)
  const look = colour === undefined || hidesColour(to) || to === 'dots' ? plain : paintedWith(plain, colour, to)
  const own = isStock(from) || isStock(to) ? undefined : s.marker,
    marker = !rule.marker ? undefined : (own ?? (byLine(to) ? noMarker() : withColour(colour, s.number)))
  const kept = alongBars(keptFor(s.kept, to), to).filter((k) => k.name !== 'c:invertIfNegative')
  return {
    ...s,
    look,
    marker,
    lineBlanks: undefined,
    smooth: rule.smooth && s.smooth,
    points: pointsFor(s.points, from, to),
    labels: labelsFor(s.labels, rule),
    kept: [...seriesKept(to).filter((k) => !kept.some((x) => x.name === k.name)), ...kept],
  }
}
export const dotMarker = (colour: Element): Element =>
  element('c:marker', {}, [
    element('c:symbol', { val: 'circle' }),
    element('c:size', { val: 8 }),
    element('c:spPr', {}, [filledWith(colour), element('a:ln', {}, [element('a:noFill')])]),
  ])
const withColour = (colour: Element | undefined, number: number): Element =>
  dotMarker(colour ?? fillColour(seriesLook('column', number)) ?? asColourElement({ theme: 'accent1' }))
export const withoutParts = (e: Element, ...names: readonly string[]): Element =>
  withChildren(e, pulled(e, ...names).children)
