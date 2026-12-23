import { columnLetters } from '../model/address.ts'
import { mostColumns } from '../model/ids.ts'
import type { CellNode } from './cell-node.ts'
export function fromR1C1(text: string, at: CellNode['at']): string | undefined {
  const cut = text.lastIndexOf('!'),
    parts = text
      .slice(cut + 1)
      .split(':')
      .map((part) => /^(?=[RC])(R(?:\[(-?\d+)\]|(\d+))?)?(C(?:\[(-?\d+)\]|(\d+))?)?$/i.exec(part))
  const place = (
    said: string | undefined,
    move: string | undefined,
    fixed: string | undefined,
    own: number,
  ): number | undefined =>
    said === undefined ? undefined : fixed !== undefined ? Number(fixed) : own + Number(move ?? 0)
  const written = parts.map((m) =>
      m === null ? undefined : { row: place(m[1], m[2], m[3], at.row), column: place(m[4], m[5], m[6], at.column) },
    ),
    [first] = written
  if (
    first === undefined ||
    written.some(
      (w) =>
        w === undefined ||
        (w.row ?? 1) < 1 ||
        (w.column ?? 1) < 1 ||
        (w.column ?? 1) > mostColumns ||
        (w.row === undefined) !== (first.row === undefined) ||
        (w.column === undefined) !== (first.column === undefined),
    )
  )
    return undefined
  const spots = written.map((w) => `${w?.column === undefined ? '' : columnLetters(w.column)}${w?.row ?? ''}`),
    whole = first.row === undefined || first.column === undefined
  return text.slice(0, cut + 1) + (whole && spots.length === 1 ? [...spots, ...spots] : spots).join(':')
}
