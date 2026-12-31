import { Effect } from 'effect'
import { isRefusal, refuse, type Refusal } from '@office/core'
import { notThere, roleFrom } from '../access/roles.ts'
import type { Artifact } from '../store/artifact.ts'
import { draftFile } from '../store/draft-file.ts'
import type { Transaction } from '../store/together/transaction.ts'
import type { FileHistory } from './file-history.ts'
import type { FilesInUse } from './files-in-use.ts'
import { nameOfFile, type FileKey } from './held.ts'
import type { Served } from './open-file.ts'
import type { OpenFiles } from './open-files.ts'
import type { Agreed, Opened, Saved, World } from './requested-files.ts'
import type { Trouble } from './trouble.ts'

export class FilesAsSaved {
  readonly #world: World
  readonly #open: OpenFiles
  readonly #history: FileHistory
  constructor(world: World, open: OpenFiles, history: FileHistory) {
    this.#world = world
    this.#open = open
    this.#history = history
  }
  type(row: Artifact): Served | Refusal {
    return (
      this.#world.types.get(row.type) ??
      (row.gone && roleFrom(row.role) !== 'owner'
        ? notThere()
        : refuse('unsupported', 'This server cannot open this kind of file'))
    )
  }
  bring(
    tx: Transaction,
    organisation: string,
    row: Artifact,
    branch: string,
    keep: { readonly missed: (saved: Saved) => void; readonly files: FilesInUse },
    agreed?: Agreed & { readonly role: number },
  ): Effect.Effect<Opened | Refusal | undefined, Trouble> {
    return Effect.gen({ self: this }, function* () {
      const key: FileKey = { organisation, artifact: row.id, branch },
        name = nameOfFile(key)
      const draft = branch === 'main' ? undefined : yield* tx.one(draftFile.one, { draft: branch, artifact: row.id })
      if (branch !== 'main' && draft === undefined) return undefined
      const type = this.type(row)
      if (isRefusal(type)) return type
      const target = draft?.revision ?? row.revision
      let held = this.#open.get(name)
      if (held !== undefined && held.revision > target) {
        this.#open.drop(name)
        held = undefined
      }
      if (held === undefined) {
        const from = draft === undefined ? row.revision : 0
        held = yield* this.#history.version(tx, key, type, draft, from, keep.files.arrives)
        this.#open.keep(held)
      }
      keep.files.uses(held)
      const its = held,
        missed = yield* this.#history.between(tx, key, held.revision, target)
      if (missed.length > 0) this.#open.drop(name)
      for (const change of missed) held.catchUp(change)
      if (missed.length > 0) this.#open.keep(held)
      for (const { change } of missed) keep.missed({ key, change, held: its })
      if (held.revision !== target) {
        this.#open.drop(name)
        return yield* Effect.die(new Error(`The history of ${row.id} has a gap`))
      }
      held.use(this.#world.now().getTime())
      return { row, role: roleFrom(agreed?.role ?? row.role), held, type, draft, agreed }
    })
  }
}
