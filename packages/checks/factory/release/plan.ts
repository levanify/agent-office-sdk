import { Result, Schema } from 'effect'
import { readAs } from '@office/core'

const Judge = Schema.Literals(['Office', 'File', 'Rule', 'Browser'])
export type Judge = typeof Judge.Type
export const everyEdit = 'every edit'
export interface Line {
  readonly id: string
  readonly does: string
  readonly judge: Judge
  readonly unit: string
}
export interface Unit {
  readonly name: string
  readonly needs: readonly string[]
  readonly needsOwner: boolean
}
const rows = (text: string): readonly (readonly string[])[] =>
  text
    .split('\n')
    .filter((line) => line.startsWith('| '))
    .map((line) =>
      line
        .split('|')
        .slice(1, -1)
        .map((cell) => cell.replaceAll('**', '').trim()),
    )

export function linesIn(capabilities: string): readonly Line[] {
  const lines = rows(capabilities).flatMap((cells): readonly Line[] => {
      const [id = '', does = ''] = cells,
        judge = readAs(Judge, cells.at(-2)),
        unit = cells.at(-1) ?? ''
      if (!/^[A-Z]\d{2}$/.test(id)) return []
      if (id.startsWith('A')) return [{ id, does, judge: 'Rule', unit: everyEdit }]
      return Result.isSuccess(judge) && cells.length >= 5 ? [{ id, does, judge: judge.success, unit }] : []
    }),
    twice = lines.filter((line, i) => lines.findIndex((other) => other.id === line.id) !== i)
  if (lines.length === 0 || twice.length > 0)
    throw new Error(
      `docs/capabilities.md ${lines.length === 0 ? 'has no lines' : `names these lines twice: ${twice.map((line) => line.id).join(', ')}`}`,
    )
  return lines
}
export function unitsIn(buildUnits: string): readonly Unit[] {
  const units = rows(buildUnits).flatMap((cells): readonly Unit[] =>
    /^\d\.\d+$/.test(cells[0] ?? '') && cells.length === 4
      ? [{ name: cells[0] ?? '', needs: cells[2]?.match(/\d\.\d+/g) ?? [], needsOwner: cells[3] === 'Yes' }]
      : [],
  )
  if (units.length === 0) throw new Error('docs/build-units.md has no table of units in their order')
  return units
}
export function linesOf({
  lines,
  units,
  upTo,
}: {
  readonly lines: readonly Line[]
  readonly units: readonly Unit[]
  readonly upTo: string
}): readonly Line[] {
  const last = units.findIndex((unit) => unit.name === upTo),
    lost = lines.filter((line) => line.unit !== everyEdit && !units.some((unit) => unit.name === line.unit))
  if (last < 0 || lost.length > 0)
    throw new Error(
      last < 0
        ? `There is no unit ${upTo}`
        : `These lines belong to no unit: ${lost.map((line) => `${line.id} (${line.unit})`).join(', ')}`,
    )
  return lines.filter((line) => line.unit === everyEdit || units.findIndex((unit) => unit.name === line.unit) <= last)
}
