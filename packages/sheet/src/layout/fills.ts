import { rectangle, type Frame, type Instruction } from '@office/draw'
import type { Fill } from '../model/style.ts'
import type { CellLooks } from './cell-looks.ts'

type Pattern = Exclude<Fill['pattern'], 'none' | 'solid' | 'gradient'>
const size = 0.75
const tiles: Readonly<Record<Pattern, readonly string[]>> = {
  gray0625: ['#.......', '........', '....#...', '........'], gray125: ['#...', '..#.'], lightGray: ['#...', '..#.', '#.#.', '..#.'], mediumGray: ['#.', '.#'], darkGray: ['##.#', '.###', '##.#', '####'],
  darkHorizontal: ['####', '####', '....', '....'], lightHorizontal: ['####', '....', '....', '....'], darkVertical: ['##..'], lightVertical: ['#...'],
  darkDown: ['##..', '.##.', '..##', '#..#'], lightDown: ['#...', '.#..', '..#.', '...#'], darkUp: ['..##', '.##.', '##..', '#..#'], lightUp: ['...#', '..#.', '.#..', '#...'],
  darkGrid: ['##..', '##..', '..##', '..##'], lightGrid: ['####', '#...', '#...', '#...'], darkTrellis: ['####', '.##.', '####', '#..#'], lightTrellis: ['#...', '.#.#', '..#.', '.#.#'],
}
const most = 60_000

export const isFilled = (fill: Fill): boolean => fill.pattern !== 'none'
export function drawFill(fill: Fill, frame: Frame, looks: CellLooks): readonly Instruction[] {
  const { pattern } = fill
  if (pattern === 'none' || frame.width <= 0 || frame.height <= 0) return []
  const path = rectangle(frame.x, frame.y, frame.width, frame.height), front = looks.colour(fill.colour), back = looks.colour(fill.back)
  if (pattern === 'solid') return [{ kind: 'path', path, fill: { kind: 'solid', colour: front ?? back ?? '#FFFFFF' } }]
  if (pattern === 'gradient') return [{ kind: 'path', path, fill: { kind: 'linear', from: [frame.x, frame.y], to: [frame.x, frame.y + frame.height], stops: [{ at: 0, colour: front ?? '#FFFFFF' }, { at: 1, colour: back ?? '#FFFFFF' }] } }]
  const tile = tiles[pattern], dots = dotsIn(tile, frame), behind: readonly Instruction[] = back === undefined ? [{ kind: 'path', path, fill: { kind: 'solid', colour: '#FFFFFF' } }] : [{ kind: 'path', path, fill: { kind: 'solid', colour: back } }]
  return [...behind, dots === undefined ? { kind: 'path', path, fill: { kind: 'solid', colour: front ?? '#000000', opacity: share(tile) } } : { kind: 'path', path: dots, fill: { kind: 'solid', colour: front ?? '#000000' } }]
}
const share = (tile: readonly string[]): number => tile.join('').replaceAll('.', '').length / tile.join('').length
function dotsIn(tile: readonly string[], frame: Frame): string | undefined {
  const rows = Math.round(frame.height / size), columns = Math.round(frame.width / size)
  if (rows * columns > most) return undefined
  let path = ''
  for (let row = 0; row < rows; row++) {
    const pattern = tile[(row + Math.round(frame.y / size)) % tile.length] ?? ''
    for (let column = 0; column < columns;) {
      let long = 0
      while (column + long < columns && pattern[(column + long + Math.round(frame.x / size)) % pattern.length] === '#') long++
      if (long === 0) { column++; continue }
      path += rectangle(frame.x + column * size, frame.y + row * size, long * size, size)
      column += long
    }
  }
  return path
}
