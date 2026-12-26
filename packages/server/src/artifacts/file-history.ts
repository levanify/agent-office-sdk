import { isRefusal } from '@office/core'
import { change as changes } from '../store/change.ts'
import type { DraftFile } from '../store/draft-file.ts'
import { person } from '../store/person.ts'
import { snapshot } from '../store/snapshot.ts'
import type { FileStore, Transaction } from '../store/together/transaction.ts'
import { changeFrom, HeldFile, type FileKey, type Weighed } from './held.ts'
import type { Served } from './open-file.ts'
import { inTurns } from './in-turns.ts'
import { NeedsRoom, type Admitted, type OpenFiles } from './open-files.ts'
import { Stopped } from './requested-files.ts'

export class FileHistory {
  readonly #files: FileStore
  readonly #open: OpenFiles
  constructor(files: FileStore, open: OpenFiles) {
    this.#files = files
    this.#open = open
  }
  async version(
    tx: Transaction,
    key: FileKey,
    type: Served,
    draft: DraftFile | undefined,
    revision: number,
    arrives: (one: Admitted) => void,
  ): Promise<HeldFile> {
    if (draft !== undefined) {
      const began = await this.version(tx, { ...key, branch: 'main' }, type, undefined, draft.began_at, arrives),
        its = new HeldFile(key, began.file, 0, began.weight)
      for (const change of await this.between(tx, key, 0, revision)) its.catchUp(change)
      return its
    }
    const from = await tx.one(snapshot.before, { artifact: key.artifact, revision })
    if (from === undefined) throw new Error(`${key.artifact} has no saved file`)
    const bytes = await this.#files.get(key.organisation, from.path),
      missing = await this.between(tx, key, from.revision, revision),
      weight = type.weighs(bytes),
      admitted = this.#open.admit(
        key,
        missing.reduce((sum, change) => sum + change.weight, weight),
      )
    if (admitted instanceof NeedsRoom) throw admitted
    if (isRefusal(admitted)) throw new Stopped(admitted)
    arrives(admitted)
    const held = new HeldFile(
      key,
      await inTurns((isOver) => type.opening(bytes, isOver), this.#open.others),
      from.revision,
      weight,
    )
    admitted.holds(held)
    for (const change of missing) held.catchUp(change)
    return held
  }
  async between(tx: Transaction, key: FileKey, after: number, to: number): Promise<readonly Weighed[]> {
    if (after >= to) return []
    const rows = await tx.all(changes.between, { artifact: key.artifact, branch: key.branch, after, to })
    const names = new Map(
      (await tx.all(person.some, { ids: [...new Set(rows.map((r) => r.person_id))] })).map((p) => [p.id, p.name]),
    )
    return rows.map((row) => changeFrom(row, names))
  }
  async reach(tx: Transaction, held: HeldFile, revision: number): Promise<void> {
    if (revision < held.oldest) held.remember(await this.between(tx, held.key, revision, held.oldest))
  }
}
