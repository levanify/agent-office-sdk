import { deflateRawSync, inflateRawSync } from 'node:zlib'
import { ChangeId, Recorded, RequestId, Revision, type Change, type Place } from '@office/core'
import type { ChangeRow } from '../store/change.ts'
import type { OpenFile } from './open-file.ts'

export interface FileKey { readonly organisation: string; readonly artifact: string; readonly branch: string }
export const nameOfFile = (key: FileKey): string => `${key.organisation}/${key.artifact}/${key.branch}`
export interface Hold { readonly place: Place; readonly connection: string; readonly person: string; readonly name: string; readonly colour: string }

export const packed = (recorded: Recorded): Uint8Array => deflateRawSync(JSON.stringify(recorded), { level: 1 })
export const unpacked = (bytes: Uint8Array): Recorded => Recorded.parse(JSON.parse(inflateRawSync(bytes).toString('utf8')))
export const changeFrom = (row: ChangeRow, names: ReadonlyMap<string, string>): Change => ({
  id: ChangeId.parse(row.id), revision: Revision.parse(row.revision), changeId: row.change_id, by: row.person_id, byName: names.get(row.person_id) ?? 'Someone', via: row.via, session: row.connection, at: row.at.toISOString(),
  requestId: RequestId.parse(row.request_id), undoes: row.undoes.map((id) => ChangeId.parse(id)), says: row.says, recorded: unpacked(row.recorded),
})

export class HeldFile {
  readonly key: FileKey
  readonly file: OpenFile
  readonly #holds = new Map<string, Hold>()
  readonly #openedBy = new Set<string>()
  #changes: Change[] = []
  #revision: number
  #number = -1
  #usedAt = 0
  constructor(key: FileKey, file: OpenFile, revision: number) {
    this.key = key
    this.file = file
    this.#revision = revision
  }
  get revision(): number { return this.#revision }
  get oldest(): number { return this.#revision - this.#changes.length }
  get number(): number { return this.#number }
  get usedAt(): number { return this.#usedAt }
  get holds(): ReadonlyMap<string, Hold> { return this.#holds }
  after(revision: number): readonly Change[] { return this.#changes.slice(Math.max(0, this.#changes.length - (this.#revision - revision))) }
  changeAt(revision: number): Change | undefined { return this.#changes[revision - this.oldest - 1] }

  wasOpenedBy(person: string): boolean { return this.#openedBy.has(person) }
  openedBy(person: string): void { this.#openedBy.add(person) }
  use(now: number): void { this.#usedAt = now }
  owned(number: number): void { if (number !== this.#number) this.#holds.clear(); this.#number = number }
  beside(number: number, holds: ReadonlyMap<string, Hold>): void { this.#holds.clear(); for (const [id, hold] of holds) this.#holds.set(id, hold); this.#number = number }
  hold(id: string, hold: Hold): void { this.#holds.set(id, hold) }
  letGo(id: string): Hold | undefined { const hold = this.#holds.get(id); this.#holds.delete(id); return hold }

  catchUp(saved: Change): void { const change = this.file.inNewestShape(saved); this.file.replay(change.recorded); this.done(change) }
  done(change: Change): void {
    if (change.revision !== this.#revision + 1) throw new Error(`Change ${change.revision} does not follow ${this.#revision}`)
    this.#changes.push(change)
    this.#revision = change.revision
  }
  undone(): void {
    const last = this.#changes.pop()
    if (last === undefined) throw new Error('There is nothing to take back')
    this.file.takeBack(last.recorded)
    this.#revision -= 1
  }
  remember(earlier: readonly Change[]): void { this.#changes = [...earlier.map(this.file.inNewestShape), ...this.#changes] }
  forget(keep: number): void { if (this.#changes.length > keep * 2) this.#changes = this.#changes.slice(-keep) }
  asOf<T>(revision: number, look: () => T): T {
    const later = this.after(revision)
    for (const change of [...later].reverse()) this.file.takeBack(change.recorded)
    try { return look() } finally { for (const change of later) this.file.replay(change.recorded) }
  }
}
