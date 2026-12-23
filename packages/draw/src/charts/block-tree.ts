import type { Plot, Rows, Value } from './chart-spec.ts'
import { numberAt } from './chart-scales.ts'
import type { Varying } from './point-looks.ts'

type Blocks = Extract<Plot, { readonly kind: 'blocks' }>
export interface Block {
  readonly name: string
  readonly branch: number
  readonly value: number
  readonly firstRow: number
  readonly row?: number | undefined
  readonly inside: readonly Block[]
}
export interface Branch {
  readonly name: string
  readonly firstRow: number
}
interface Leaf {
  readonly row: number
  readonly path: readonly string[]
  readonly value: number
  readonly branch: number
}

const said = (value: Value | undefined): string => (value === null || value === undefined ? '' : String(value))
export function pathsOf({ keys, labels }: Rows): readonly (readonly string[])[] {
  const outerFirst = labels.levels.toReversed(),
    headings: string[] = []
  return keys.map((_, row) => {
    const own = outerFirst.map((level) => said(level[row])),
      depth = own.findLastIndex((text) => text !== '') + 1
    for (const [level, text] of own.slice(0, depth).entries()) {
      if (text === '' || text === headings[level]) continue
      headings.length = level
      headings[level] = text
    }
    return depth === 0
      ? [String(row + 1)]
      : own.slice(0, depth).map((text, level) => (text === '' ? (headings[level] ?? '') : text))
  })
}
const branchName = (path: readonly string[], row: number): string =>
  path.length > 1 ? `in ${path[0] ?? ''}` : `row ${row}`
interface Branched {
  readonly all: readonly Branch[]
  readonly byRow: readonly number[]
}
function branched(paths: readonly (readonly string[])[]): Branched {
  const known = new Map<string, number>(),
    all: Branch[] = [],
    byRow = paths.map((path, row) => {
      const name = branchName(path, row),
        there = known.get(name)
      if (there !== undefined) return there
      known.set(name, all.length)
      all.push({ name: path[0] ?? '', firstRow: row })
      return all.length - 1
    })
  return { all, byRow }
}
export const branchesIn = (plot: Blocks): Branched => branched(pathsOf(plot.rows))
export const varyingIn = (plot: Plot): Varying =>
  plot.kind === 'pie' || plot.kind === 'rings'
    ? plot.varied
    : plot.kind === 'blocks' && plot.drawn !== 'funnel'
      ? branchesIn(plot).byRow
      : false

function grouped(leaves: readonly Leaf[], level: number): readonly Block[] {
  const groups = Map.groupBy(leaves, ({ path, row }) =>
    path.length === level + 1 ? `row ${row}` : `in ${path[level] ?? ''}`,
  )
  return [...groups.values()]
    .flatMap((group): readonly Block[] => {
      const [first] = group
      if (first === undefined) return []
      const own = { name: first.path[level] ?? '', branch: first.branch, firstRow: first.row }
      if (first.path.length === level + 1) return [{ ...own, value: first.value, row: first.row, inside: [] }]
      const inside = grouped(group, level + 1)
      return [{ ...own, value: inside.reduce((sum, b) => sum + b.value, 0), inside }]
    })
    .sort((a, b) => b.value - a.value)
}
export function blocksOf(plot: Blocks): readonly Block[] {
  const paths = pathsOf(plot.rows),
    { byRow } = branched(paths),
    [series] = plot.series
  return grouped(
    paths.flatMap((path, row) => {
      const value = numberAt(series.values, row) ?? 0
      return value > 0 ? [{ row, path, value, branch: byRow[row] ?? 0 }] : []
    }),
    0,
  )
}
export const depthOf = (blocks: readonly Block[]): number =>
  blocks.reduce((most, b) => Math.max(most, 1 + depthOf(b.inside)), 0)
