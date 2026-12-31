import { Schema } from 'effect'
import { deflateRawSync, inflateRawSync } from 'node:zlib'
import { ChangeId, Recorded, RequestId, Revision, type Change, type Place } from '@office/core'
import type { ChangeRow } from '../store/change.ts'
import { weightOfChange } from './file-weight.ts'
import type { OpenFile } from './open-file.ts'

export interface FileKey {
  readonly organisation: string
  readonly artifact: string
  readonly branch: string
}
export const nameOfFile = (key: FileKey): string => `${key.organisation}/${key.artifact}/${key.branch}`
export interface Hold {
  readonly place: Place
  readonly connection: string
  readonly person: string
  readonly name: string
  readonly colour: string
}

interface Written {
  readonly bytes: Uint8Array
  readonly weight: number
}
export interface Weighed {
  readonly change: Change
  readonly weight: number
}
export function written(recorded: Recorded): Written {
  const text = JSON.stringify(recorded)
  return { bytes: deflateRawSync(text, { level: 1 }), weight: weightOfChange(text.length) }
}
export const unpacked = (bytes: Uint8Array): Recorded =>
  Schema.decodeUnknownSync(Recorded)(JSON.parse(inflateRawSync(bytes).toString('utf8')))
export function changeFrom(row: ChangeRow, names: ReadonlyMap<string, string>): Weighed {
  const text = inflateRawSync(row.recorded)
  return {
    change: changeOf(row, names, Schema.decodeUnknownSync(Recorded)(JSON.parse(text.toString('utf8')))),
    weight: weightOfChange(text.length),
  }
}
const changeOf = (row: ChangeRow, names: ReadonlyMap<string, string>, recorded: Recorded): Change => ({
  id: Schema.decodeUnknownSync(ChangeId)(row.id),
  revision: Schema.decodeUnknownSync(Revision)(row.revision),
  changeId: row.change_id,
  by: row.person_id,
  byName: names.get(row.person_id) ?? 'Someone',
  via: row.via,
  session: row.connection,
  at: row.at.toISOString(),
  requestId: Schema.decodeUnknownSync(RequestId)(row.request_id),
  undoes: row.undoes.map((id) => Schema.decodeUnknownSync(ChangeId)(id)),
  says: row.says,
  recorded,
})

export type AsOf = <T>(revision: number, look: () => T) => T

export class HeldFile {
  readonly key: FileKey
  readonly file: OpenFile
  readonly #holds = new Map<string, Hold>()
  readonly #openedBy = new Set<string>()
  #changes: Change[] = []
  #weights: number[] = []
  #weight: number
  #weightSinceCopy = 0
  #revision: number
  #number = -1
  #usedAt = 0
  #users = 0
  constructor(key: FileKey, file: OpenFile, revision: number, weight = 0) {
    this.#weight = weight
    this.key = key
    this.file = file
    this.#revision = revision
  }
  get revision(): number {
    return this.#revision
  }
  get oldest(): number {
    return this.#revision - this.#changes.length
  }
  get number(): number {
    return this.#number
  }
  get usedAt(): number {
    return this.#usedAt
  }
  get weight(): number {
    return this.#weight
  }
  get weightSinceCopy(): number {
    return this.#weightSinceCopy
  }
  get isInUse(): boolean {
    return this.#users > 0
  }
  get holds(): ReadonlyMap<string, Hold> {
    return this.#holds
  }
  after(revision: number): readonly Change[] {
    return this.#changes.slice(Math.max(0, this.#changes.length - (this.#revision - revision)))
  }
  changeAt(revision: number): Change | undefined {
    return this.#changes[revision - this.oldest - 1]
  }

  wasOpenedBy(person: string): boolean {
    return this.#openedBy.has(person)
  }
  openedBy(person: string): void {
    this.#openedBy.add(person)
  }
  use(now: number): void {
    this.#usedAt = now
  }
  enters(): void {
    this.#users++
  }
  leaves(): void {
    this.#users--
  }
  owned(number: number): void {
    if (number !== this.#number) this.#holds.clear()
    this.#number = number
  }
  beside(number: number, holds: ReadonlyMap<string, Hold>): void {
    this.#holds.clear()
    for (const [id, hold] of holds) this.#holds.set(id, hold)
    this.#number = number
  }
  hold(id: string, hold: Hold): void {
    this.#holds.set(id, hold)
  }
  letGo(id: string): Hold | undefined {
    const hold = this.#holds.get(id)
    this.#holds.delete(id)
    return hold
  }

  weighed(snapshot: number, revision: number): void {
    this.#weightSinceCopy = this.#weights
      .slice(Math.max(0, revision - this.oldest))
      .reduce((sum, weight) => sum + weight, 0)
    this.#weight = snapshot + this.#weightSinceCopy
  }
  catchUp({ change: saved, weight }: Weighed): void {
    const change = this.file.inNewestShape(saved)
    this.file.replay(change.recorded)
    this.done(change, weight)
  }
  done(change: Change, weight = 0): void {
    if (change.revision !== this.#revision + 1)
      throw new Error(`Change ${change.revision} does not follow ${this.#revision}`)
    this.#changes.push(change)
    this.#weights.push(weight)
    this.#weight += weight
    this.#weightSinceCopy += weight
    this.#revision = change.revision
  }
  undone(): void {
    const last = this.#changes.pop()
    if (last === undefined) throw new Error('There is nothing to take back')
    const weight = this.#weights.pop() ?? 0
    this.#weight -= weight
    this.#weightSinceCopy -= weight
    this.file.takeBack(last.recorded)
    this.#revision -= 1
  }
  remember(earlier: readonly Weighed[]): void {
    this.#changes = [...earlier.map(({ change }) => this.file.inNewestShape(change)), ...this.#changes]
    this.#weights = [...earlier.map(({ weight }) => weight), ...this.#weights]
    this.#weight += earlier.reduce((sum, { weight }) => sum + weight, 0)
  }
  forget(keep: number): void {
    if (this.#changes.length <= keep * 2) return
    this.#changes = this.#changes.slice(-keep)
    this.#weights = this.#weights.slice(-keep)
  }
  asOf<T>(revision: number, look: () => T): T {
    return this.walked((asOf) => asOf(revision, look))
  }
  walked<T>(walk: (asOf: AsOf) => T): T {
    let at = this.#revision
    const go = (to: number): void => {
      for (; at > Math.max(to, this.oldest); at--) {
        const change = this.changeAt(at)
        if (change !== undefined) this.file.takeBack(change.recorded)
      }
      for (; at < Math.min(to, this.#revision); at++) {
        const change = this.changeAt(at + 1)
        if (change !== undefined) this.file.replay(change.recorded)
      }
    }
    try {
      return walk((revision, look) => {
        go(revision)
        return look()
      })
    } finally {
      go(this.#revision)
    }
  }
}
