import { StoredEdit, type ArtifactKind, type Lost, type Role, type Waiting } from '@office/core'
import { z } from 'zod'
import { report } from './failure.ts'

export interface Recovery {
  readonly service: string
  readonly organisation: string
  readonly session: string
  readonly generation: string
  readonly current: () => boolean
  readonly read: () => string | undefined
  readonly replace: (previous: string | undefined, next: string | undefined) => boolean
}
interface File {
  readonly id: string
  readonly kind: ArtifactKind
  readonly me: { readonly id: string }
}
const batch = z.strictObject({
  changeId: z.string().min(1),
  base: z.number().int().nonnegative(),
  edits: z.array(StoredEdit).min(1),
  says: z.string(),
  review: z.strictObject({ reason: z.string(), message: z.string() }).optional(),
})
const checkpoint = z.strictObject({ version: z.literal(1), scope: z.string(), batches: z.array(batch) })
type Batch = z.infer<typeof batch>
const pending = ({ changeId, says, base, recorded }: Waiting): Batch => ({
  changeId,
  says,
  base,
  edits: [...recorded.edits],
})
const review = ({ changeId, edits, says, reason, message }: Lost): Batch => ({
  changeId,
  edits: [...edits],
  says,
  base: 0,
  review: { reason, message },
})
export class EditJournal {
  readonly #store: Recovery
  readonly #file: File
  #scope: string | undefined
  #text: string | undefined
  #version = -1
  #review: readonly Lost[] = []
  #stopped = false
  constructor(store: Recovery, file: File) {
    this.#store = store
    this.#file = file
  }
  #key(role: Role, generation: string | undefined): string | undefined {
    const { service, organisation, session, generation: expected, current } = this.#store
    const { id, kind, me } = this.#file
    if (
      !current() ||
      role === 'viewer' ||
      expected !== generation ||
      expected === '' ||
      service === '' ||
      organisation === '' ||
      session === '' ||
      id === '' ||
      me.id === ''
    )
      return undefined
    return JSON.stringify([service, organisation, session, me.id, generation, id, kind, role])
  }
  update(
    connected: boolean,
    generation: string | undefined,
    role: Role,
    restore: (items: readonly Batch[]) => void,
    state: () => { readonly version: number; readonly waiting: readonly Waiting[]; readonly lost: readonly Lost[] },
  ): string | undefined {
    if (this.#stopped || (this.#scope === undefined && !connected)) return undefined
    try {
      const key = this.#key(role, generation)
      if (key === undefined || (this.#scope !== undefined && key !== this.#scope)) return this.#stop()
      if (this.#scope === undefined) {
        this.#scope = key
        this.#text = this.#store.read()
        if (this.#text !== undefined) {
          const parsed = checkpoint.safeParse(JSON.parse(this.#text))
          if (!parsed.success || parsed.data.scope !== key) return this.#stop()
          const { batches } = parsed.data
          if (
            batches.some((b) => !b.changeId.startsWith(this.#store.generation + '-')) ||
            new Set(batches.map((b) => b.changeId)).size !== batches.length
          )
            return this.#stop()
          restore(batches)
        }
      }
      const { version, waiting, lost } = state()
      if (version === this.#version && lost === this.#review) return undefined
      this.#version = version
      this.#review = lost
      const batches = [...lost.map(review), ...waiting.map(pending)]
      const next = batches.length === 0 ? undefined : JSON.stringify({ version: 1, scope: key, batches })
      if (this.#text !== next && !this.#store.replace(this.#text, next)) return this.#stop()
      this.#text = next
      return undefined
    } catch (error) {
      return report(error, () => this.#stop())
    }
  }
  #stop(): string {
    this.#stopped = true
    return 'Local recovery is unavailable. Keep this file open until your changes are saved.'
  }
}
export type { Batch }
