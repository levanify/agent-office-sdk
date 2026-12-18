import type { Change } from './change.ts'

export function standing(changes: readonly Change[]): readonly Change[] {
  const gone = new Set<string>()
  for (const change of [...changes].reverse()) {
    if (gone.has(change.id) || change.undoes.length === 0) continue
    const known = change.undoes.every((id) => changes.some((c) => c.id === id))
    if (!known) continue
    gone.add(change.id)
    for (const id of change.undoes) gone.add(id)
  }
  return changes.filter((c) => !gone.has(c.id))
}
