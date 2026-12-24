import { attribute, child, childrenOf, textOf, type Element } from '@office/ooxml'
import { blockKindOf } from './block-rules.ts'
import { pathsOf } from './block-tree.ts'
import type { BlockKind, Rows } from './chart-spec.ts'

export interface BlockGroup {
  readonly path: readonly string[]
  readonly keys: readonly number[]
}
export interface NumberedGroup extends BlockGroup {
  readonly number: number
}
export interface BlockNumbers {
  readonly ofRow: readonly number[]
  readonly groups: readonly NumberedGroup[]
  readonly count: number
}
interface OpenGroup {
  readonly at: number
  readonly number: number
  readonly path: readonly string[]
}
export function numbersOf({ drawn, rows }: { readonly drawn: BlockKind; readonly rows: Rows }): BlockNumbers {
  if (drawn === 'funnel') return { ofRow: rows.keys.map((_, row) => row), groups: [], count: rows.keys.length }
  const ofRow: number[] = [],
    groups: OpenGroup[] = [],
    members: number[][] = []
  let open: readonly OpenGroup[] = [],
    count = 0
  for (const [row, path] of pathsOf(rows).entries()) {
    const names = path.slice(0, -1),
      ended = names.findIndex((name, level) => open[level]?.path[level] !== name),
      going = open.slice(0, ended < 0 ? names.length : ended),
      started = names.slice(going.length).map((_, i): OpenGroup => ({
        at: groups.length + i,
        number: count++,
        path: path.slice(0, going.length + i + 1),
      }))
    groups.push(...started)
    members.push(...started.map(() => []))
    open = [...going, ...started]
    for (const { at } of open) members[at]?.push(rows.keys[row] ?? row)
    ofRow.push(count++)
  }
  return { ofRow, groups: groups.map(({ at, number, path }) => ({ number, path, keys: members[at] ?? [] })), count }
}

const placeOf = (depth: number, key: number): string => `${depth} ${key}`
export function groupsByRow<G extends BlockGroup>(groups: readonly G[]): (depth: number, key: number) => G | undefined {
  const known = new Map(groups.flatMap((g) => g.keys.map((key) => [placeOf(g.path.length, key), g] as const)))
  return (depth, key) => known.get(placeOf(depth, key))
}

export function levelsIn(dim: Element | undefined, count: number): readonly (readonly (string | null)[])[] {
  return childrenOf(dim, 'cx:lvl').map((lvl) => {
    const points = new Map(childrenOf(lvl, 'cx:pt').map((p) => [Number(attribute(p, 'idx')), textOf(p)]))
    return Array.from({ length: count }, (_, i) => points.get(i) ?? null)
  })
}
export const namesAreMissing = (texts: Element | undefined): boolean =>
  child(texts, 'cx:f') !== undefined && child(texts, 'cx:lvl') === undefined
export function numbersIn(
  series: Element | undefined,
  data: Element | undefined,
  keys: readonly number[],
): BlockNumbers | undefined {
  const drawn = blockKindOf(attribute(series, 'layoutId')),
    texts = child(data, 'cx:strDim')
  return drawn === undefined || (drawn !== 'funnel' && namesAreMissing(texts))
    ? undefined
    : numbersOf({ drawn, rows: { keys, labels: { kind: 'levels', levels: levelsIn(texts, keys.length) } } })
}
