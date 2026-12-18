import type { Instruction, Stroke } from '@office/draw'
import type { Box } from '../model/address.ts'
import type { Borders, Line } from '../model/style.ts'
import type { CellLooks } from './cell-looks.ts'

const pixel = 0.75
interface LineLook { readonly weight: number; readonly width: number; readonly dash: readonly number[] }
const lookOf: Readonly<Record<Exclude<Line['kind'], 'none'>, LineLook>> = {
  hair: { weight: 1, width: 1, dash: [1, 1] }, dotted: { weight: 2, width: 1, dash: [2, 2] }, dashDotDot: { weight: 3, width: 1, dash: [9, 3, 3, 3, 3, 3] }, dashDot: { weight: 4, width: 1, dash: [9, 3, 3, 3] }, dashed: { weight: 5, width: 1, dash: [3, 1] }, thin: { weight: 6, width: 1, dash: [] },
  mediumDashDotDot: { weight: 7, width: 2, dash: [9, 3, 3, 3, 3, 3] }, slantDashDot: { weight: 8, width: 2, dash: [11, 1, 5, 1] }, mediumDashDot: { weight: 9, width: 2, dash: [9, 3, 3, 3] }, mediumDashed: { weight: 10, width: 2, dash: [9, 3] }, medium: { weight: 11, width: 2, dash: [] },
  double: { weight: 12, width: 3, dash: [] }, thick: { weight: 13, width: 3, dash: [] },
}
export function stronger(first: Line | undefined, second: Line | undefined): Line | undefined {
  const a = first === undefined || first.kind === 'none' ? undefined : first, b = second === undefined || second.kind === 'none' ? undefined : second
  if (a === undefined || b === undefined) return a ?? b
  return a.kind !== 'none' && b.kind !== 'none' && lookOf[a.kind].weight > lookOf[b.kind].weight ? a : b
}
export const joinedBorders = (own: Borders, rule: Borders | undefined): Borders => (rule === undefined ? own : { ...own, ...Object.fromEntries(Object.entries(rule).filter(([, line]) => line !== undefined)) })

interface Run { readonly line: Line; readonly from: number; readonly to: number }
export class BorderRuns {
  readonly #looks: CellLooks
  readonly #down = new Map<number, readonly Run[]>()
  readonly #across = new Map<number, readonly Run[]>()
  constructor(looks: CellLooks) { this.#looks = looks }
  readonly down = (x: number, from: number, to: number, line: Line | undefined): void => { this.#down.set(x, joined(this.#down.get(x) ?? [], from, to, line)) }
  readonly across = (y: number, from: number, to: number, line: Line | undefined): void => { this.#across.set(y, joined(this.#across.get(y) ?? [], from, to, line)) }
  readonly drawn = (): readonly Instruction[] => {
    const groups = new Map<string, { readonly stroke: Stroke; readonly paths: readonly string[] }>()
    for (const [along, runs, way] of [...[...this.#across].map(([at, r]) => [at, r, 'across'] as const), ...[...this.#down].map(([at, r]) => [at, r, 'down'] as const)]) {
      for (const { line, from, to } of runs) {
        if (line.kind === 'none') continue
        const { width, dash } = lookOf[line.kind], colour = this.#looks.colour(line.colour) ?? '#000000', key = `${line.kind}|${colour}`, double = line.kind === 'double', solid = dash.length === 0
        const group = groups.get(key) ?? { stroke: { colour, width: (double ? 1 : width) * pixel, ...(solid ? {} : { dash: dash.map((d) => d * pixel) }) }, paths: [] }, begins = from - pixel * (solid ? Math.ceil(width / 2) : 0), ends = to + (width === 3 ? pixel : 0)
        const centre = along - (width === 2 ? pixel : pixel / 2)
        const paths = (double ? [centre - pixel, centre + pixel] : [centre]).map((at) => (way === 'down' ? `M${at} ${begins}V${ends}` : `M${begins} ${at}H${ends}`))
        groups.set(key, { ...group, paths: [...group.paths, ...paths] })
      }
    }
    return [...groups.values()].map(({ stroke, paths }): Instruction => ({ kind: 'path', path: paths.join(''), stroke }))
  }
}
const sameLine = (a: Line, b: Line): boolean => a === b || (a.kind === b.kind && JSON.stringify(a.colour) === JSON.stringify(b.colour))
function joined(runs: readonly Run[], from: number, to: number, line: Line | undefined): readonly Run[] {
  if (line === undefined || line.kind === 'none') return runs
  const last = runs.at(-1)
  return last !== undefined && last.to === from && sameLine(last.line, line) ? [...runs.slice(0, -1), { ...last, to }] : [...runs, { line, from, to }]
}
export function diagonals(borders: Borders, box: { readonly x: number; readonly y: number; readonly width: number; readonly height: number }, looks: CellLooks): readonly Instruction[] {
  const { diagonal, up, down } = borders
  if (diagonal === undefined || diagonal.kind === 'none' || (up !== true && down !== true)) return []
  const { width, dash } = lookOf[diagonal.kind], right = box.x + box.width - pixel, bottom = box.y + box.height - pixel
  const path = `${down === true ? `M${box.x} ${box.y}L${right} ${bottom}` : ''}${up === true ? `M${box.x} ${bottom}L${right} ${box.y}` : ''}`
  return [{ kind: 'path', path, stroke: { colour: looks.colour(diagonal.colour) ?? '#000000', width: (diagonal.kind === 'double' ? 1 : width) * pixel, ...(dash.length === 0 ? {} : { dash: dash.map((d) => d * pixel) }) } }]
}
export const insideOf = (box: Box | undefined, row: number, column: number): boolean => box !== undefined && row >= box.fromRow && row <= box.toRow && column >= box.fromColumn && column <= box.toColumn
