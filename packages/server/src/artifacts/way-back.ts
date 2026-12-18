import type { Change, StoredEdit } from '@office/core'

interface Step { readonly to: number; readonly edits: readonly StoredEdit[] }
function sameStateBefore(changes: readonly Change[], at: number): number | undefined {
  const undone = new Set<string>(changes[at]?.undoes), first = undone.size === 0 ? -1 : changes.findIndex((c) => undone.has(c.id)), between = changes.slice(Math.max(first, 0), at)
  const isWhole = first >= 0 && undone.size === between.filter((c) => undone.has(c.id)).length && between.every((c) => undone.has(c.id) || c.recorded.edits.length === 0)
  return isWhole ? first : undefined
}
function stepsBetween(changes: readonly Change[]): ReadonlyMap<number, readonly Step[]> {
  const steps = new Map<number, Step[]>(changes.map((_, i) => [i, []]))
  const add = (from: number, step: Step): void => { steps.set(from, [...steps.get(from) ?? [], step]) }
  for (const [i, { recorded }] of changes.entries()) {
    add(i + 1, { to: i, edits: recorded.undo })
    add(i, { to: i + 1, edits: recorded.edits })
    const same = sameStateBefore(changes, i)
    if (same === undefined) continue
    add(i + 1, { to: same, edits: [] })
    add(same, { to: i + 1, edits: [] })
  }
  return steps
}
export function wayBack(changes: readonly Change[], to: number): readonly StoredEdit[] {
  const steps = stepsBetween(changes), open = new Map<number, readonly Step[]>([[changes.length, []]]), cost = new Map([[changes.length, 0]]), done = new Set<number>()
  while (open.size > 0) {
    const [at, taken] = [...open].reduce((best, next) => ((cost.get(next[0]) ?? 0) < (cost.get(best[0]) ?? 0) ? next : best))
    if (at === to) return taken.flatMap((s) => s.edits)
    open.delete(at)
    done.add(at)
    for (const step of steps.get(at) ?? []) {
      const total = (cost.get(at) ?? 0) + step.edits.length
      if (done.has(step.to) || total >= (cost.get(step.to) ?? Infinity)) continue
      cost.set(step.to, total)
      open.set(step.to, [...taken, step])
    }
  }
  throw new Error('There is no way back to an earlier version of this file')
}
