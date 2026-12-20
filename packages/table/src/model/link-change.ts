import { placeFrom, record, refuse, type NonEmpty, type Touch } from '@office/core'
import { z } from 'zod'
import { recordId, type Base, type BaseReader } from './records.ts'
import { Relation, relationId, relationSpec, targets } from './relation.ts'

export const defineRelation = record({ kind: z.literal('create'), spec: relationSpec })
export const replaceLinks = record({ kind: z.literal('replace'), id: relationId, source: recordId, before: targets, after: targets })
export const linkChange = z.discriminatedUnion('kind', [defineRelation, record({ kind: z.literal('remove'), spec: relationSpec }), replaceLinks])
export type LinkChange = z.output<typeof linkChange>

const missing = () => refuse('deleted', 'Choose an existing relationship, source and targets')
const stale = () => refuse('changed_since', 'Read the current links before changing them')

export function checkLinks(state: BaseReader, change: LinkChange) {
  if (change.kind !== 'replace') {
    const { id, sourceTable, targetTable } = change.spec
    if (!state.tables.has(sourceTable) || !state.tables.has(targetTable)) return missing()
    const existing = state.relations.get(id)
    if (change.kind === 'create') return existing === undefined ? undefined : stale()
    if (existing === undefined) return missing()
    if (state.calculations.get(sourceTable)?.some(c => 'relation' in c && c.relation === id)) return stale()
    if (existing.forward.size !== 0 || JSON.stringify(existing.spec) !== JSON.stringify(change.spec)) return stale()
    return undefined
  }
  const relation = state.relations.get(change.id)
  if (relation === undefined) return missing()
  const { sourceTable, targetTable } = relation.spec
  if (!state.tables.get(sourceTable)?.rows.has(change.source)) return missing()
  const rows = state.tables.get(targetTable)?.rows
  if (rows === undefined || change.after.some(id => !rows.has(id))) return missing()
  const current = relation.forward.get(change.source) ?? []
  if (current.length !== change.before.length || current.some((id, index) => id !== change.before[index])) return stale()
  return undefined
}

export function linkTouches(state: BaseReader, change: LinkChange): NonEmpty<Touch> {
  if (change.kind !== 'replace') return [
    { writes: placeFrom(change.spec.id), what: 'existence' },
    { uses: placeFrom(change.spec.sourceTable), what: 'existence' },
    { uses: placeFrom(change.spec.targetTable), what: 'existence' },
  ]
  const relation = state.relations.get(change.id)
  if (relation === undefined) throw new Error('Missing checked relation')
  const { sourceTable, targetTable } = relation.spec
  const uses: Touch[] = []
  for (const target of new Set([...change.before, ...change.after])) uses.push({ uses: placeFrom(targetTable + '/' + target), what: 'existence' })
  return [
    { writes: placeFrom(change.id + '/' + change.source), what: 'content' },
    { uses: placeFrom(sourceTable + '/' + change.source), what: 'existence' }, ...uses,
  ]
}

export function applyLinks(state: Base, change: LinkChange): LinkChange {
  if (change.kind === 'create') {
    state.addRelation(new Relation(change.spec))
    return { kind: 'remove', spec: change.spec }
  }
  if (change.kind === 'remove') {
    state.dropRelation(change.spec.id)
    return { kind: 'create', spec: change.spec }
  }
  const relation = state.relations.get(change.id)
  if (relation === undefined) throw new Error('Missing checked relation')
  relation.replace(change.source, change.after)
  return { ...change, before: change.after, after: change.before }
}
