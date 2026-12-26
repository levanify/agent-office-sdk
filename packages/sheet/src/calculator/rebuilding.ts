import { agree } from './agreeing.ts'
import type { CellNode } from './cell-node.ts'
import type { Evaluation } from './evaluation.ts'
import {
  joinedMoves,
  type MovedResult,
  type PlacedCell,
  type ResultWriter,
  type StartingValue,
} from './moved-results.ts'
import { hasNoRoom } from './in-doubt.ts'
import type { Rounds } from './rounds.ts'
import type { Workings } from './workings.ts'

export interface Rebuilders {
  readonly workings: Workings
  readonly evaluation: Evaluation
  readonly rounds: Rounds
  readonly writer: ResultWriter
}
export interface Rebuilding {
  readonly reliant: readonly PlacedCell[]
  readonly onlyMoved: boolean
  readonly draws: boolean
}
export interface Rebuilt {
  readonly moved: readonly MovedResult[]
  readonly unsettled: readonly CellNode[]
}
export function tellRust({ cells: { rust }, spills }: Workings, nodes: Iterable<CellNode>): void {
  if (rust === undefined) return
  for (const node of new Set([...nodes, ...spills.takeHanded()])) {
    rust.putAwake(node)
    if (node.kind === 'spilling') rust.noteList(node, spills.settledSize(node))
  }
}
export const startingNodes = (
  { cells }: Workings,
  starts: readonly StartingValue[],
): ReadonlyMap<CellNode, StartingValue['value']> =>
  new Map(
    starts.flatMap((cell) => {
      const node = cells.placed(cell)
      return node?.calculates === true ? [[node, cell.value]] : []
    }),
  )
const isOpen = ({ kind, state }: CellNode): boolean => kind === 'spilling' && state === 'missing'
export const uncertainIn = ({ cells }: Workings): readonly (readonly [CellNode, CellNode['value']])[] =>
  cells.all.flatMap((node) => (node.state === 'may_be_old' ? [[node, node.value] as const] : []))
export function rebuilt(
  { workings, evaluation, rounds, writer }: Rebuilders,
  { reliant, onlyMoved, draws }: Rebuilding,
): Rebuilt {
  const { orphans, cells } = workings
  for (const cell of reliant) {
    const node = cells.placed(cell)
    if (node?.calculates === true) node.relies = true
  }
  const { left, changed, heads, later } = rounds.rebuilding(onlyMoved, draws)
  evaluation.starts = new Map()
  const { rust } = cells,
    asleep = changed.flatMap((cell) => writer.writeAsleep(cell) ?? [])
  if (rust !== undefined)
    for (const owner of cells.all.filter(
      (node) => node.kind === 'spilling' && !later.has(node) && !workings.spills.fits(node),
    ))
      for (const node of workings.spills.followersOf(owner))
        evaluation.recordBefore(node, { state: node.state, value: node.value, relies: node.relies })
  const waiting =
    heads.length === 0
      ? []
      : [
          ...left.filter((node) => node.kind !== 'shown' && node.usable),
          ...cells.all.filter((node) => node.kind === 'data table' && !node.usable),
        ]
  if (!waiting.some((node) => node.kind === 'data table')) rounds.workTables('rebuilding', workings.calculating, draws)
  cells.eachAsleep(writer.confirm)
  tellRust(workings, evaluation.before.keys())
  const moved = writer.written(orphans, (was, node) => was.state === node.state && agree(was.value, node.value))
  return {
    moved: asleep.length === 0 ? moved : joinedMoves(asleep, moved),
    unsettled:
      rust === undefined
        ? []
        : [
            ...heads,
            ...waiting,
            ...cells.all.filter((node) => !later.has(node) && (hasNoRoom(node, workings, evaluation) || isOpen(node))),
          ],
  }
}
