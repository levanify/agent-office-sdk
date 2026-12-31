export type Edit = Readonly<Record<string, unknown>>
interface Spot {
  readonly sheet: string
  readonly row: number
  readonly column: number
}
export interface Table {
  readonly sheet: string
  readonly names: number
  readonly column: number
  readonly second: number
  readonly head: number
  readonly rows: readonly { readonly item: string; readonly row: number }[]
}
interface Change {
  readonly says: string
  readonly edits: readonly Edit[]
}
type Below = (most: number) => number

export const letter = (n: number): string => String.fromCharCode(65 + n),
  at = ({ sheet, row, column }: Spot): string => `${sheet}!${letter(column)}${row + 1}`
export const pick = <T>(below: Below, from: readonly [T, ...(readonly T[])]): T => from[below(from.length)] ?? from[0]
export function sorting({ sheet, names, column, second, head, rows }: Table, below: Below): Change {
  const last = rows.at(-1)?.row ?? head + 1,
    by = pick(below, [names, column, second]),
    descending = below(2) === 1,
    how = below(6),
    end = Math.max(column, second)
  const [from, to, left, right] =
      how === 0
        ? [head + 1, last, column, column]
        : how === 1
          ? [head + 2, Math.max(head + 3, last - 1), names, end]
          : [head + 1, last, names, end],
    key = left === right ? column : by
  const range = `${at({ sheet, row: from, column: left })}:${letter(right)}${to + 1}`
  return {
    says: `sorts ${range} by ${letter(key)}${descending ? ', the largest first' : ''}`,
    edits: [{ edit: 'sort', range, by: [{ column: letter(key), descending }], headings: false }],
  }
}
export function shifting({ sheet, names, column, second, head, rows }: Table, below: Below): Change {
  const one = rows[below(rows.length)]?.row ?? head + 1,
    how = below(6),
    left = letter(names),
    right = letter(Math.max(column, second)),
    line = `${sheet}!${left}${one + 1}:${right}${one + 1}`
  const edit: Edit =
    how === 0
      ? { edit: 'insertRows', before: `${sheet}!${one + 1}`, count: 1 + below(2) }
      : how === 1 && column < 6
        ? { edit: 'insertColumns', before: `${sheet}!${letter(column)}:${letter(column)}`, count: 1 }
        : how === 2
          ? { edit: 'insertCells', range: line, shift: 'down' }
          : how === 3
            ? { edit: 'deleteCells', range: line, shift: 'up' }
            : how === 4
              ? { edit: 'deleteRows', rows: `${sheet}!${one + 1}:${one + 1}` }
              : { edit: 'insertRows', before: `${sheet}!${head + 1}`, count: 1 }
  return { says: `${String(edit['edit'])} at ${line}`, edits: [edit] }
}
export function moving({ sheet, names, column, second, head, rows }: Table, below: Below): Change {
  const pick = (): number => rows[below(rows.length)]?.row ?? head + 1,
    one = pick(),
    other = pick(),
    end = letter(Math.max(column, second)),
    left = letter(names),
    line = (row: number): string => `${sheet}!${left}${row + 1}:${end}${row + 1}`,
    how = below(4),
    last = (rows.at(-1)?.row ?? head) + 1
  const to = sheet === 'Sheet1' ? 'Other!B3' : 'Sheet1!A20',
    aside = `${sheet}!${left}58`,
    back = `${aside}:${end}58`
  const edits: readonly Edit[] =
    how === 0
      ? [{ edit: 'moveCells', from: `${sheet}!${left}${head + 1}:${end}${last}`, to }]
      : how === 1
        ? [{ edit: 'moveCells', from: line(one), to: `${sheet}!${left}${last + 2}` }]
        : how === 2 && one !== other
          ? [{ edit: 'moveCells', from: line(one), to: `${sheet}!${left}${other + 1}` }]
          : one === other
            ? [{ edit: 'moveCells', from: line(one), to: `${sheet}!${left}${last + 1}` }]
            : [
                { edit: 'moveCells', from: line(one), to: aside },
                { edit: 'moveCells', from: line(other), to: `${sheet}!${left}${one + 1}` },
                { edit: 'moveCells', from: back, to: `${sheet}!${left}${other + 1}` },
              ]
  return {
    says: edits.map((e) => `cuts ${String(e['from'])} and pastes it at ${String(e['to'])}`).join(', then '),
    edits,
  }
}
