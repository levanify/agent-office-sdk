import { cosine, rectangle, sine, type Frame, type Instruction } from '@office/draw'
import type { FormatRule } from '../model/sheet-parts.ts'
import { iconPaths, iconSets, type IconShape } from './icons.data.ts'

export interface Icon {
  readonly shape: IconShape
  readonly colour: string
}
export const iconSize = 12

export function iconOf(value: number, limits: readonly number[], rule: FormatRule): Icon | undefined {
  const icons = iconSets.get(rule.icons ?? '3TrafficLights1')
  if (icons === undefined) return undefined
  let at = 0
  limits.forEach((limit, i) => {
    if (i > 0 && (rule.stops[i]?.inclusive === false ? value > limit : value >= limit)) at = i
  })
  const found = icons[rule.reversed === true ? icons.length - 1 - at : at]
  return found === undefined ? undefined : { shape: found[0], colour: found[1] }
}
export const iconsNamed = (name: string): readonly Icon[] =>
  (iconSets.get(name) ?? []).map(([shape, colour]) => ({ shape, colour }))
const round = (radius: number): string =>
  `M${8 - radius} 8C${8 - radius} ${8 - radius * 0.5523} ${8 - radius * 0.5523} ${8 - radius} 8 ${8 - radius}C${8 + radius * 0.5523} ${8 - radius} ${8 + radius} ${8 - radius * 0.5523} ${8 + radius} 8C${8 + radius} ${8 + radius * 0.5523} ${8 + radius * 0.5523} ${8 + radius} 8 ${8 + radius}C${8 - radius * 0.5523} ${8 + radius} ${8 - radius} ${8 + radius * 0.5523} ${8 - radius} 8Z`
function slice(quarters: number): string {
  let path = 'M8 8L8 2'
  for (let step = 1; step <= quarters * 12; step++) path += `L${8 + 6 * sine(step * 7.5)} ${8 - 6 * cosine(step * 7.5)}`
  return `${path}Z`
}
const solid = (path: string, colour: string): Instruction => ({ kind: 'path', path, fill: { kind: 'solid', colour } })
function shapeOf({ shape, colour }: Icon): readonly Instruction[] {
  const white = '#FFFFFF',
    pale = '#BFBFBF'
  switch (shape) {
    case 'light':
      return [solid(round(6.5), colour)]
    case 'framed_light':
      return [solid(rectangle(0.5, 0.5, 15, 15), '#404040'), solid(round(5.5), colour)]
    case 'tick_disc':
    case 'cross_disc':
    case 'exclamation_disc': {
      const mark = iconPaths[shape === 'tick_disc' ? 'tick' : shape === 'cross_disc' ? 'cross' : 'exclamation']
      return [
        solid(round(7.5), colour),
        { kind: 'group', matrix: [0.7, 0, 0, 0.7, 2.4, 2.4], inside: [solid(mark, white)] },
      ]
    }
    case 'triangle':
      return [solid(iconPaths.triangle, colour)]
    case 'star_full':
      return [solid(iconPaths.star, colour)]
    case 'star_empty':
      return [
        { kind: 'path', path: iconPaths.star, fill: { kind: 'solid', colour: white }, stroke: { colour, width: 1 } },
      ]
    case 'star_half':
      return [
        { kind: 'path', path: iconPaths.star, fill: { kind: 'solid', colour: white }, stroke: { colour, width: 1 } },
        solid(iconPaths.half_star, colour),
      ]
    case 'bars0':
    case 'bars1':
    case 'bars2':
    case 'bars3':
    case 'bars4':
      return [0, 1, 2, 3].map((n) =>
        solid(rectangle(1 + n * 3.7, 11 - n * 3, 3, 4 + n * 3), n < Number(shape.slice(-1)) ? colour : pale),
      )
    case 'pie0':
    case 'pie1':
    case 'pie2':
    case 'pie3':
    case 'pie4': {
      const full = Number(shape.slice(-1))
      return [
        {
          kind: 'path',
          path: round(6.5),
          fill: { kind: 'solid', colour: full === 4 ? colour : white },
          stroke: { colour, width: 1 },
        },
        ...(full > 0 && full < 4 ? [solid(slice(full), colour)] : []),
      ]
    }
    case 'boxes0':
    case 'boxes1':
    case 'boxes2':
    case 'boxes3':
    case 'boxes4':
      return [0, 1, 2, 3].map((n) =>
        solid(rectangle(1 + (n % 2) * 7.5, n < 2 ? 8.5 : 1, 6.5, 6.5), n < Number(shape.slice(-1)) ? colour : pale),
      )
    case 'up':
    case 'down':
    case 'side':
    case 'up_side':
    case 'down_side':
    case 'diamond':
    case 'flag':
    case 'tick':
    case 'cross':
    case 'exclamation':
    case 'rise':
    case 'flat':
    case 'fall':
      return [solid(iconPaths[shape], colour)]
  }
}
export function drawIcon(icon: Icon, frame: Frame, place: 'left' | 'center' | 'right'): readonly Instruction[] {
  const size = Math.min(iconSize, Math.max(0, frame.height - 1.5), Math.max(0, frame.width - 1.5)),
    scale = size / 16
  if (size <= 0) return []
  return [
    {
      kind: 'group',
      matrix: [
        scale,
        0,
        0,
        scale,
        place === 'center'
          ? frame.x + (frame.width - size) / 2
          : place === 'right'
            ? frame.x + frame.width - size - 1.5
            : frame.x + 1.5,
        frame.y + frame.height - size - 1.5,
      ],
      inside: shapeOf(icon),
    },
  ]
}
