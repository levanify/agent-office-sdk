import {
  isRefusal,
  LocalSession,
  refuse,
  type ArtifactType,
  type PictureCutter,
  type RawEdit,
  type Refusal,
  type Role,
  type SessionEvent,
  type SessionHost,
} from '@office/core'
import type { FontBook } from '../fonts/font-book.ts'
import type { Pages } from '../model/drawing.ts'
import type { SourceKind } from '../model/trace-step.ts'
import { foreignFile } from './foreign-file.ts'
import { lockedCopy, unlocked, type FileProtection } from './protected-office.ts'

export interface SessionRead {
  readonly historyDisplay?: '2026-12-19' | undefined
  readonly what?: 'outline' | 'content' | 'object' | 'comments' | 'trace'
  readonly place?: string
  readonly after?: string
  readonly limit?: number
  readonly only?: SourceKind
}
type Copy = 'full' | 'clean' | 'numbers'
interface Written {
  readonly bytes: Uint8Array
}
interface Provider<R, W extends R, Part, Difference, Left extends Written, Format extends string, Converted> {
  readonly engine: ArtifactType<string, R, W>
  readonly readOffice: (
    bytes: Uint8Array,
    name: string,
  ) => { readonly snapshot: Uint8Array; readonly notes: readonly string[] } | Refusal
  readonly writeOffice: (
    reader: R,
    choice: { readonly format: 'office'; readonly copy: Copy; readonly place: undefined; readonly cut?: PictureCutter },
  ) => Left | Refusal
  readonly convert?: (reader: R, format: Format) => Converted | Refusal
  readonly read: (
    reader: R,
    ask: Pick<SessionRead, 'historyDisplay'> & {
      readonly what: NonNullable<SessionRead['what']>
      readonly place: string | undefined
      readonly after: string | undefined
      readonly limit: number
      readonly role: Role
      readonly only?: SourceKind
    },
  ) => Part | Refusal
  readonly differences: (before: R, after: R) => readonly Difference[]
  readonly pages: (reader: R, place: string | undefined, fonts: FontBook) => Pages | Refusal
}
const closed = (): Refusal => refuse('deleted', 'This session is closed')

export class OfficeSession<
  R,
  W extends R,
  Edit extends RawEdit,
  Part,
  Difference,
  Left extends Written,
  Format extends string = never,
  Converted = never,
> {
  readonly #session: LocalSession<R, W, Edit>
  get notes(): readonly string[] {
    return this.#session.notes
  }
  get revision(): number {
    return this.#session.revision
  }
  get disposed(): boolean {
    return this.#session.disposed
  }
  onChange(listener: (event: SessionEvent) => void): () => void {
    return this.#session.onChange(listener)
  }
  dispose(): void {
    this.#session.dispose()
  }
  save(): Uint8Array | Refusal {
    return this.#session.save()
  }
  readonly edit = (edits: readonly Edit[]): SessionEvent | Refusal => this.#session.edit(edits)
  readonly editAt = (baseRevision: number, edits: readonly Edit[]): SessionEvent | Refusal =>
    this.#session.editAt(baseRevision, edits)
  undo(): SessionEvent | Refusal {
    return this.#session.undo()
  }
  redo(): SessionEvent | Refusal {
    return this.#session.redo()
  }
  readonly #provider: Provider<R, W, Part, Difference, Left, Format, Converted>
  readonly #protection: FileProtection | undefined
  constructor(
    provider: Provider<R, W, Part, Difference, Left, Format, Converted>,
    snapshot: Uint8Array,
    host: SessionHost,
    notes?: readonly string[],
    protection?: FileProtection,
  ) {
    this.#protection = protection
    this.#session = new LocalSession(provider.engine, snapshot, host, notes)
    this.#provider = provider
  }
  read({ what = 'content', place, limit = 500, after, ...options }: SessionRead = {}): Part | Refusal {
    if (this.#session.reader === undefined) return closed()
    if (!Number.isInteger(limit) || limit < 1 || limit > 10_000)
      return refuse('invalid', 'Choose a page size between one and 10,000')
    return this.#provider.read(this.#session.reader, { what, place, limit, after, role: 'owner', ...options })
  }
  compare(snapshot: Uint8Array): { readonly revision: number; readonly differences: readonly Difference[] } | Refusal {
    if (this.#session.reader === undefined) return closed()
    return {
      revision: this.revision,
      differences: this.#provider.differences(this.#provider.engine.open(snapshot), this.#session.reader),
    }
  }
  pages(fonts: FontBook, place?: string): Pages | Refusal {
    return this.#session.reader === undefined ? closed() : this.#provider.pages(this.#session.reader, place, fonts)
  }
  exportOffice(copy: Copy = 'full'): Left | Refusal {
    return this.#protection === undefined
      ? this.#write(copy)
      : refuse('not_allowed', 'This file was opened with protection. Write it with exportProtected')
  }
  async exportProtected(
    protection = this.#protection,
    copy: Copy = 'full',
  ): Promise<(Left & { readonly revision: number }) | Refusal> {
    const { revision } = this,
      written = this.#write(copy)
    if (isRefusal(written)) return written
    if (protection === undefined) return refuse('invalid', 'Supply an encryption provider and a key handle')
    const bytes = await lockedCopy(written.bytes, protection)
    return isRefusal(bytes) ? bytes : { ...written, bytes, revision }
  }
  #write(copy: Copy): Left | Refusal {
    if (this.#session.reader === undefined || this.#session.host === undefined) return closed()
    const { cut } = this.#session.host.context()
    return this.#provider.writeOffice(this.#session.reader, {
      copy,
      format: 'office',
      place: undefined,
      ...(cut === undefined ? {} : { cut }),
    })
  }
  readonly exportAs = (format: Format): Converted | Refusal => {
    if (this.#session.reader === undefined) return closed()
    return (
      this.#provider.convert?.(this.#session.reader, format) ??
      refuse('unsupported', 'This file has no other copy formats')
    )
  }
}

export class OfficeFactory<
  R,
  W extends R,
  Edit extends RawEdit,
  Part,
  Difference,
  Left extends Written,
  Format extends string = never,
  Converted = never,
> {
  readonly #provider: Provider<R, W, Part, Difference, Left, Format, Converted>
  constructor(provider: Provider<R, W, Part, Difference, Left, Format, Converted>) {
    this.#provider = provider
  }
  create(title: string, host: SessionHost): OfficeSession<R, W, Edit, Part, Difference, Left, Format, Converted> {
    return this.open(this.#provider.engine.empty(title), host)
  }
  open(snapshot: Uint8Array, host: SessionHost): OfficeSession<R, W, Edit, Part, Difference, Left, Format, Converted> {
    return new OfficeSession(this.#provider, snapshot, host)
  }
  importOffice(
    bytes: Uint8Array,
    name: string,
    host: SessionHost,
  ): OfficeSession<R, W, Edit, Part, Difference, Left, Format, Converted> | Refusal {
    const read = foreignFile(() => this.#provider.readOffice(bytes, name))
    return isRefusal(read) ? read : new OfficeSession(this.#provider, read.snapshot, host, read.notes)
  }
  async openProtected(
    bytes: Uint8Array,
    name: string,
    host: SessionHost,
    protection: FileProtection,
  ): Promise<OfficeSession<R, W, Edit, Part, Difference, Left, Format, Converted> | Refusal> {
    const opened = await unlocked(bytes, protection)
    if (isRefusal(opened)) return opened
    const read = foreignFile(() => this.#provider.readOffice(opened, name))
    return isRefusal(read) ? read : new OfficeSession(this.#provider, read.snapshot, host, read.notes, protection)
  }
}
