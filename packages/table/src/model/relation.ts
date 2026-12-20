import { lastingId, listOf, record } from '@office/core'
import { z } from 'zod'
import { recordId, tableId, tableLabel, type Row } from './records.ts'

export const relationId = lastingId('Relation', 'l_')
export const relationSpec = record({ id: relationId, sourceTable: tableId, targetTable: tableId, label: tableLabel })
  .refine(spec => spec.sourceTable !== spec.targetTable)
export const targets = listOf(recordId).refine(items => new Set(items).size === items.length)
export type RelationSpec = z.output<typeof relationSpec>
type Id = Row['id']
export interface RelationReader {
  readonly spec: RelationSpec
  readonly forward: ReadonlyMap<Id, readonly Id[]>
  readonly reverse: ReadonlyMap<Id, ReadonlySet<Id>>
}

export class Relation implements RelationReader {
  readonly spec: RelationSpec
  readonly #forward = new Map<Id, readonly Id[]>()
  readonly #reverse = new Map<Id, Set<Id>>()
  constructor(spec: RelationSpec) { this.spec = spec }
  get forward(): ReadonlyMap<Id, readonly Id[]> { return this.#forward }
  get reverse(): ReadonlyMap<Id, ReadonlySet<Id>> { return this.#reverse }
  replace(source: Id, ids: readonly Id[]): void {
    for (const id of this.#forward.get(source) ?? []) {
      const sources = this.#reverse.get(id)
      sources?.delete(source)
      if (sources?.size === 0) this.#reverse.delete(id)
    }
    if (ids.length === 0) this.#forward.delete(source)
    else this.#forward.set(source, ids)
    for (const id of ids) {
      const sources = this.#reverse.get(id) ?? new Set<Id>()
      sources.add(source)
      this.#reverse.set(id, sources)
    }
  }
}
