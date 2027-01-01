import { Schema } from 'effect'

export const SeenCell = Schema.Struct({
  state: Schema.String,
  error: Schema.optional(Schema.String),
  value: Schema.optional(Schema.Union([Schema.String, Schema.Finite, Schema.Boolean, Schema.Null])),
})
type SeenCell = typeof SeenCell.Type
type Typed = Readonly<Record<'edit' | 'at', string>> & { readonly values: readonly (readonly [number])[] }
export const mostEdits = 1_000
const letterA = 65,
  letters = 26,
  digits = 13
export const lettersOf = (column: number): string =>
  column < 1
    ? ''
    : lettersOf(Math.floor((column - 1) / letters)) + String.fromCharCode(letterA + ((column - 1) % letters))
export const columnOf = (name: string): number =>
  name.split('').reduce((sum, letter) => sum * letters + letter.charCodeAt(0) - letterA + 1, 0)
interface Run {
  readonly from: number
  readonly values: readonly (readonly [number])[]
}
export function raised(
  range: string | undefined,
  cells: readonly (readonly SeenCell[])[],
  percent: number,
): readonly Typed[] {
  const [, sheet = '', left, top] = /^(.*!)?([A-Z]+)(\d+)(?::[A-Z]+\d+)?$/.exec(range ?? '') ?? []
  if (left === undefined || top === undefined) return []
  return (cells[0] ?? []).flatMap((_, across) => {
    const runs = cells.reduce<readonly Run[]>((all, row, down) => {
      const cell = row[across],
        last = all.at(-1)
      if (cell?.state !== 'typed' || typeof cell.value !== 'number') return all
      const value = [Number(((cell.value * (100 + percent)) / 100).toPrecision(digits))] as const
      return last?.from !== undefined && last.from + last.values.length === down
        ? [...all.slice(0, -1), { from: last.from, values: [...last.values, value] }]
        : [...all, { from: down, values: [value] }]
    }, [])
    return runs.map(({ from, values }) => ({
      edit: 'setCells',
      at: `${sheet}${lettersOf(columnOf(left) + across)}${Number(top) + from}`,
      values,
    }))
  })
}
