import { rectangle, type Frame, type Instruction } from '@office/draw'
import { attribute, child, elementsOf, flagAt, localName, numberAt, readXml, type Element } from '@office/ooxml'
import { readColour } from '../file/colours.ts'
import type { FormatRule } from '../model/sheet-parts.ts'
import type { CellLooks } from './cell-looks.ts'
import { mixed } from '../calculator/mixing.ts'

export interface Bar {
  readonly from: number
  readonly to: number
  readonly axis: number | undefined
  readonly colour: string
  readonly gradient: boolean
  readonly edge: string | undefined
  readonly axisColour: string
  readonly fromRight: boolean
}
interface Details {
  readonly least: number
  readonly most: number
  readonly gradient: boolean
  readonly negative: string | undefined
  readonly edge: string | undefined
  readonly axis: 'automatic' | 'middle' | 'none'
  readonly axisColour: string
  readonly leastIsAutomatic: boolean
  readonly mostIsAutomatic: boolean
  readonly fromRight: boolean
}
const red = '#FF0000',
  usual = '#638EC6'

function details(rule: FormatRule, looks: Pick<CellLooks, 'colour'>): Details {
  const inside = rule.kept === undefined ? [] : elementsOf(readXml(rule.kept)),
    bars = inside.flatMap((r) => elementsOf(r).filter((e) => localName(e.name) === 'dataBar')),
    newer = bars.find((b) => b.name.startsWith('x14:')),
    plain = bars.find((b) => !b.name.startsWith('x14:'))
  const colour = (name: string): string | undefined => {
    const e = child(newer, `x14:${name}`)
    return e === undefined ? undefined : looks.colour(readColour(e))
  }
  if (newer === undefined && rule.signedBar === true)
    return {
      least: 0,
      most: 100,
      gradient: rule.bar?.solid !== true,
      negative: rule.bar?.negative === undefined ? undefined : looks.colour(rule.bar.negative),
      edge: rule.bar?.outline === undefined ? undefined : looks.colour(rule.bar.outline),
      axis: rule.bar?.axis ?? 'automatic',
      axisColour: '#000000',
      leastIsAutomatic: false,
      mostIsAutomatic: false,
      fromRight: rule.bar?.fromRight === true,
    }
  if (newer === undefined)
    return {
      least: numberAt(plain, 'minLength') ?? 10,
      most: numberAt(plain, 'maxLength') ?? 90,
      gradient: true,
      negative: undefined,
      edge: undefined,
      axis: 'none',
      axisColour: '#000000',
      leastIsAutomatic: false,
      mostIsAutomatic: false,
      fromRight: false,
    }
  const limits = elementsOf(newer)
      .filter((e: Element) => localName(e.name) === 'cfvo')
      .map((e) => attribute(e, 'type')),
    axis = attribute(newer, 'axisPosition')
  return {
    least: numberAt(newer, 'minLength') ?? 0,
    most: numberAt(newer, 'maxLength') ?? 100,
    gradient: flagAt(newer, 'gradient') ?? true,
    negative:
      flagAt(newer, 'negativeBarColorSameAsPositive') === true ? undefined : (colour('negativeFillColor') ?? red),
    edge: flagAt(newer, 'border') === true ? colour('borderColor') : undefined,
    axis: axis === 'none' ? 'none' : axis === 'middle' ? 'middle' : 'automatic',
    axisColour: colour('axisColor') ?? '#000000',
    leastIsAutomatic: limits[0] === 'autoMin',
    mostIsAutomatic: limits[1] === 'autoMax',
    fromRight: attribute(newer, 'direction') === 'rightToLeft',
  }
}
export function barOf(
  value: number,
  limits: readonly number[],
  rule: FormatRule,
  looks: Pick<CellLooks, 'colour'>,
): Bar | undefined {
  const how = details(rule, looks),
    least = how.leastIsAutomatic ? Math.min(0, limits[0] ?? 0) : (limits[0] ?? 0),
    most = how.mostIsAutomatic ? Math.max(0, limits[1] ?? 0) : (limits[1] ?? 0)
  const colour = looks.colour(rule.stops.find((s) => s.colour !== undefined)?.colour) ?? usual,
    span = most - least,
    at = Math.min(most, Math.max(least, value))
  const common = { gradient: how.gradient, edge: how.edge, axisColour: how.axisColour, fromRight: how.fromRight }
  if (how.axis === 'none' || least >= 0) {
    const share = span <= 0 ? (value >= most ? 1 : 0) : (at - least) / span
    return { ...common, from: 0, to: (how.least + (how.most - how.least) * share) / 100, axis: undefined, colour }
  }
  const axis = how.axis === 'middle' ? 0.5 : most <= 0 ? 1 : 0 - least / span,
    room = value < 0 ? axis : 1 - axis,
    far = value < 0 ? least : most,
    share = far === 0 ? 0 : (at / far) * room
  return {
    ...common,
    from: value < 0 ? axis - share : axis,
    to: value < 0 ? axis : axis + share,
    axis,
    colour: value < 0 ? (how.negative ?? colour) : colour,
  }
}
export function drawBar(bar: Bar, frame: Frame): readonly Instruction[] {
  const left = frame.x + 1.5,
    width = Math.max(0, frame.width - 3.75),
    top = frame.y + 0.75,
    height = Math.max(0, frame.height - 2.25),
    place = (share: number): number => left + width * (bar.fromRight ? 1 - share : share)
  const from = Math.min(place(bar.from), place(bar.to)),
    to = Math.max(place(bar.from), place(bar.to)),
    pale = mixed(bar.colour, '#FFFFFF', 0.85),
    out: Instruction[] = []
  const faded =
    bar.axis !== undefined && bar.from < bar.axis !== bar.fromRight
      ? ([pale, bar.colour] as const)
      : ([bar.colour, pale] as const)
  if (to - from > 0.1 && height > 0)
    out.push({
      kind: 'path',
      path: rectangle(from, top, to - from, height),
      fill: bar.gradient
        ? {
            kind: 'linear',
            from: [from, top],
            to: [to, top],
            stops: [
              { at: 0, colour: faded[0] },
              { at: 1, colour: faded[1] },
            ],
          }
        : { kind: 'solid', colour: bar.colour },
      ...(bar.edge === undefined ? {} : { stroke: { colour: bar.edge, width: 0.75 } }),
    })
  if (bar.axis !== undefined)
    out.push({
      kind: 'path',
      path: `M${place(bar.axis)} ${frame.y}V${frame.y + frame.height}`,
      stroke: { colour: bar.axisColour, width: 0.75, dash: [2.25, 1.5] },
    })
  return out
}
