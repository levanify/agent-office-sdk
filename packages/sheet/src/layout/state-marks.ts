import type { Frame, Instruction } from '@office/draw'
import type { Cell } from '../model/cell.ts'

const colours = { saved: '#8C8C8C', may_be_old: '#E08A00', out_of_date: '#E08A00', missing: '#C42B1C' } as const
export function stateMark(cell: Cell, { x, y, width, height }: Frame, of: string): readonly Instruction[] {
  const state = cell.result?.state
  if (state === undefined || state === 'calculated' || width < 4 || height < 4) return []
  const size = Math.min(4.5, height / 2, width / 2), bottom = y + height - 0.75
  return [{ kind: 'path', path: `M${x} ${bottom}V${bottom - size}L${x + size} ${bottom}Z`, fill: { kind: 'solid', colour: colours[state] }, of }]
}
