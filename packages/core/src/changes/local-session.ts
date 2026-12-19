import type { Context, InputOf, RawEdit } from '../define/edit.ts'
import { refuse, type Refusal } from '../define/refusal.ts'
import type { ArtifactType } from '../define/type.ts'
import type { Recorded } from './change.ts'
import { OpenArtifact, type Attempt } from './open-artifact.ts'

export type EditCommand<E> = E extends { readonly name: string } ? { readonly edit: E['name'] } & InputOf<E> : never
type Operation = 'edit' | 'undo' | 'redo'
export interface SessionHost { readonly context: () => Context }
export interface SessionEvent { readonly kind: Operation | 'disposed'; readonly revision: number; readonly recalculated: number }

const closed = (): Refusal => refuse('deleted', 'This session is closed')
export class LocalSession<Reader, Writer extends Reader, Edit extends RawEdit> {
  readonly notes: readonly string[]
  #opened: OpenArtifact<Reader, Writer> | undefined
  #host: SessionHost | undefined
  #revision = 0
  readonly #past: Recorded[] = []
  readonly #future: Recorded[] = []
  readonly #listeners = new Set<(event: SessionEvent) => void>()
  constructor(engine: ArtifactType<string, Reader, Writer>, snapshot: Uint8Array, host: SessionHost, notes: readonly string[] = []) {
    this.#opened = new OpenArtifact(engine, snapshot)
    this.#host = host
    this.notes = notes
  }
  get reader(): Reader | undefined { return this.#opened?.reader }
  get host(): SessionHost | undefined { return this.#host }
  get revision(): number { return this.#revision }
  get disposed(): boolean { return this.#opened === undefined }
  onChange(listener: (event: SessionEvent) => void): () => void {
    if (!this.disposed) this.#listeners.add(listener)
    return () => { this.#listeners.delete(listener) }
  }
  dispose(): void {
    if (this.disposed) return
    this.#opened = undefined
    this.#host = undefined
    this.#past.length = 0
    this.#future.length = 0
    const listeners = [...this.#listeners]
    this.#listeners.clear()
    for (const listener of listeners) listener({ kind: 'disposed', revision: this.#revision, recalculated: 0 })
  }
  save(): Uint8Array | Refusal { return this.#opened?.save() ?? closed() }
  readonly edit = (edits: readonly Edit[]): SessionEvent | Refusal => this.applyBatch(edits)
  undo(): SessionEvent | Refusal { return this.#reverse('undo', this.#past) }
  redo(): SessionEvent | Refusal { return this.#reverse('redo', this.#future) }
  applyBatch(edits: readonly RawEdit[]): SessionEvent | Refusal {
    if (this.#opened === undefined || this.#host === undefined) return closed()
    if (edits.length === 0) return refuse('nothing_to_change', 'Supply at least one edit')
    const context = this.#host.context()
    return this.#record('edit', this.#opened.request(edits, context, { now: context.now, fresh: 'no' }))
  }
  #reverse(kind: 'undo' | 'redo', stack: readonly Recorded[]): SessionEvent | Refusal {
    if (this.#opened === undefined || this.#host === undefined) return closed()
    const prior = stack.at(-1)
    if (prior === undefined) return refuse('nothing_to_change', `Nothing to ${kind}`)
    return this.#record(kind, this.#opened.accept(prior.undo, { now: this.#host.context().now, fresh: 'no' }, {}, 'undo'))
  }
  #record(kind: Operation, result: Recorded | Attempt): SessionEvent | Refusal {
    if ('refusal' in result) return result.refusal
    if (kind === 'edit') this.#future.length = 0
    else if (kind === 'undo') this.#past.pop()
    else this.#future.pop()
    if (kind === 'undo') this.#future.push(result)
    else this.#past.push(result)
    const event = { kind, revision: ++this.#revision, recalculated: result.moved }
    const listeners = [...this.#listeners]
    for (const listener of listeners) listener(event)
    return event
  }
}
