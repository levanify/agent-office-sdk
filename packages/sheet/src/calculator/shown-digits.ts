import { readFormat } from '@office/draw'
import { roundTo } from '../values/rounding.ts'

export function roundedAsShown(value: number, format: string): number {
  const { sections, conditional } = readFormat(format), section = conditional ? undefined : value < 0 ? sections[1] ?? sections[0] : value === 0 ? sections[2] ?? sections[0] : sections[0]
  if (section === undefined) return value
  const point = section.pieces.findIndex((p) => p.kind === 'point'), places = point < 0 ? 0 : section.pieces.slice(point).filter((p) => p.kind === 'digit').length
  if (section.kind === 'number' && section.pieces.some((p) => p.kind === 'digit')) return roundTo(value, places + section.shift, Math.round)
  if (section.kind !== 'scientific' || value === 0) return value
  const after = section.pieces.slice(Math.max(point, 0), section.pieces.findIndex((p) => p.kind === 'power')).filter((p) => p.kind === 'digit').length
  return Number(value.toExponential(point < 0 ? 0 : after))
}
