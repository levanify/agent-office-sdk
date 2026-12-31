import { NeedsRoom, Stopped } from './signals.ts'
import { Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { isRefusal } from '@office/core'
import { change as changes } from '../store/change.ts'
import type { DraftFile } from '../store/draft-file.ts'
import { person } from '../store/person.ts'
import { snapshot } from '../store/snapshot.ts'
import type { FileStore, Transaction } from '../store/together/transaction.ts'
import { changeFrom, HeldFile, type FileKey, type Weighed } from './held.ts'
import type { Served } from './open-file.ts'
import { inTurns } from './in-turns.ts'
import type { Admitted, OpenFiles } from './open-files.ts'

export class FileHistory {
  readonly #files: FileStore
  readonly #open: OpenFiles
  constructor(files: FileStore, open: OpenFiles) {
    this.#files = files
    this.#open = open
  }
  version(
    tx: Transaction,
    key: FileKey,
    type: Served,
    draft: DraftFile | undefined,
    revision: number,
    arrives: (one: Admitted) => void,
  ): Effect.Effect<HeldFile, Trouble> {
    return Effect.gen({ self: this }, function* () {
      if (draft !== undefined) {
        const began = yield* this.version(tx, { ...key, branch: 'main' }, type, undefined, draft.began_at, arrives),
          its = new HeldFile(key, began.file, 0, began.weight)
        for (const change of yield* this.between(tx, key, 0, revision)) its.catchUp(change)
        return its
      }
      const from = yield* tx.one(snapshot.before, { artifact: key.artifact, revision })
      if (from === undefined) return yield* Effect.die(new Error(`${key.artifact} has no saved file`))
      const bytes = yield* this.#files.get(key.organisation, from.path),
        missing = yield* this.between(tx, key, from.revision, revision),
        weight = type.weighs(bytes),
        admitted = this.#open.admit(
          key,
          missing.reduce((sum, change) => sum + change.weight, weight),
        )
      if (admitted instanceof NeedsRoom) return yield* admitted
      if (isRefusal(admitted)) return yield* new Stopped({ refusal: admitted })
      arrives(admitted)
      const held = new HeldFile(
        key,
        yield* inTurns((isOver) => type.opening(bytes, isOver), this.#open.others),
        from.revision,
        weight,
      )
      admitted.holds(held)
      for (const change of missing) held.catchUp(change)
      return held
    })
  }
  between(tx: Transaction, key: FileKey, after: number, to: number): Effect.Effect<readonly Weighed[], Trouble> {
    return Effect.gen(function* () {
      if (after >= to) return []
      const rows = yield* tx.all(changes.between, { artifact: key.artifact, branch: key.branch, after, to })
      const names = new Map(
        (yield* tx.all(person.some, { ids: [...new Set(rows.map((r) => r.person_id))] })).map((p) => [p.id, p.name]),
      )
      return rows.map((row) => changeFrom(row, names))
    })
  }
  reach(tx: Transaction, held: HeldFile, revision: number): Effect.Effect<void, Trouble> {
    return Effect.gen({ self: this }, function* () {
      if (revision < held.oldest) held.remember(yield* this.between(tx, held.key, revision, held.oldest))
    })
  }
}
