import { sine, drawText, type Frame, type Instruction, type TextLayout } from '@office/draw'
import type { Curve } from '../model/text-warp.ts'

export type Baseline = (x: number) => number
export function baseline(
  { preset, bend }: Curve,
  frame: Frame,
  layout: TextLayout,
  anchor: 'top' | 'middle' | 'bottom',
): Baseline {
  const turned = layout.matrix !== undefined
  const left = turned ? 0 : frame.x,
    width = turned ? frame.height : frame.width,
    height = turned ? frame.width : frame.height
  const amplitude = (height * bend) / 100
  const origin = anchor === 'top' ? amplitude : anchor === 'bottom' ? -amplitude : 0
  return (x) => {
    const t = Math.max(0, Math.min(1, (x - left) / Math.max(1, width)))
    switch (preset) {
      case 'up':
        return origin + amplitude * (1 - 8 * t * (1 - t))
      case 'down':
        return origin - amplitude * (1 - 8 * t * (1 - t))
      case 'wave':
        return origin - amplitude * sine(360 * t)
      case 'doubleWave':
        return origin - amplitude * sine(720 * t)
      case 'slantUp':
        return origin + amplitude * (1 - 2 * t)
      case 'slantDown':
        return origin + amplitude * (2 * t - 1)
    }
  }
}
export function* strips(frame: Frame, curve: Baseline) {
  const count = Math.min(512, Math.max(1, Math.ceil(frame.width / 2)))
  const width = frame.width / count
  for (let i = 0; i < count; i++) {
    const x = frame.x + width * i
    yield { x, y: frame.y + curve(x + width / 2), width, height: frame.height }
  }
}
function bent(item: Instruction, curve: Baseline): readonly Instruction[] {
  switch (item.kind) {
    case 'group':
    case 'clip':
      return [{ ...item, inside: item.inside.flatMap((part) => bent(part, curve)) }]
    case 'glyphs': {
      const shifts = new Map<number, number>()
      const glyphs = item.glyphs.map((g) => {
        const dy = shifts.get(g.from) ?? curve(g.x + g.advance / 2)
        shifts.set(g.from, dy)
        return { ...g, y: g.y + dy }
      })
      return [{ ...item, glyphs }]
    }
    case 'link':
      return Array.from(strips(item.frame, curve), (frame) => ({ ...item, frame }))
    case 'path': {
      const line = /^M([^ ]+) ([^H]+)H([^V]+)(?:V([^H]+)H.+Z)?$/.exec(item.path)
      if (!line) return [item]
      const x = Number(line[1]),
        y = Number(line[2]),
        width = Number(line[3]) - x
      const height = line[4] === undefined ? 0 : Number(line[4]) - y
      const strip = Array.from(strips({ x, y, width, height }, curve))
      const edge = strip.map((s) => s.x + ' ' + s.y)
      edge.push(x + width + ' ' + (y + curve(x + width)))
      if (height !== 0) {
        edge.push(x + width + ' ' + (y + height + curve(x + width)))
        for (const part of strip.reverse()) edge.push(part.x + ' ' + (part.y + height))
      }
      return [{ ...item, path: 'M' + edge.join('L') + (height !== 0 ? 'Z' : '') }]
    }
    case 'picture':
      return [item]
  }
}
export function pathText(layout: TextLayout, curve: Baseline | undefined) {
  const instructions = drawText(layout)
  return curve ? instructions.flatMap((item) => bent(item, curve)) : instructions
}
