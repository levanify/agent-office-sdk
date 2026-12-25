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
import { protectedCopy, type OpenedFile } from './protected-copy.ts'
import { staysProtected, unlocked, type FileProtection } from './protected-office.ts'
import { everyRight, rightsOn, type UsagePolicy, type UsageRights } from './usage-rights.ts'

export interface SessionRead {
  readonly historyDisplay?: '2026-12-19' | undefined
  readonly what?: 'outline' | 'content' | 'object' | 'comments' | 'trace' | 'checks' | 'macros' | 'addIns'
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
  readonly convert?: (
    reader: R,
    format: Format,
    choice: { readonly copy: 'full'; readonly cut?: PictureCutter },
  ) => Converted | Refusal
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
const cannotEdit = (): Refusal => refuse('not_allowed', 'You may read this file but not change it')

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
    return this.rights.export
      ? this.#session.save()
      : refuse('not_allowed', 'You may not take the content of this file out of its protection')
  }
  readonly edit = (edits: readonly Edit[]): SessionEvent | Refusal =>
    this.rights.edit ? this.#session.edit(edits) : cannotEdit()
  readonly editAt = (baseRevision: number, edits: readonly Edit[]): SessionEvent | Refusal =>
    this.rights.edit ? this.#session.editAt(baseRevision, edits) : cannotEdit()
  undo(): SessionEvent | Refusal {
    return this.rights.edit ? this.#session.undo() : cannotEdit()
  }
  redo(): SessionEvent | Refusal {
    return this.rights.edit ? this.#session.redo() : cannotEdit()
  }
  readonly #provider: Provider<R, W, Part, Difference, Left, Format, Converted>
  readonly #opened: OpenedFile | undefined
  get rights(): UsageRights {
    return this.#opened?.rights ?? everyRight
  }
  constructor(
    provider: Provider<R, W, Part, Difference, Left, Format, Converted>,
    snapshot: Uint8Array,
    host: SessionHost,
    notes?: readonly string[],
    opened?: OpenedFile,
  ) {
    this.#opened = opened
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
    return this.#opened === undefined ? this.#write(copy) : staysProtected()
  }
  async exportProtected(
    protection = this.#opened?.protection,
    copy: Copy = 'full',
    policy?: UsagePolicy,
  ): Promise<(Left & { readonly revision: number }) | Refusal> {
    const { revision } = this,
      written = this.#write(copy)
    if (isRefusal(written)) return written
    if (protection === undefined) return refuse('invalid', 'Supply an encryption provider, a file name and a key')
    const bytes = await protectedCopy(written.bytes, protection, this.#opened, policy)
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
    if (this.#session.reader === undefined || this.#session.host === undefined) return closed()
    if (this.#opened !== undefined) return staysProtected()
    const { cut } = this.#session.host.context()
    return (
      this.#provider.convert?.(this.#session.reader, format, { copy: 'full', ...(cut === undefined ? {} : { cut }) }) ??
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
    host: SessionHost,
    protection: FileProtection,
  ): Promise<OfficeSession<R, W, Edit, Part, Difference, Left, Format, Converted> | Refusal> {
    const opened = await unlocked(bytes, protection)
    if (isRefusal(opened)) return opened
    const rights = await rightsOn(bytes, protection)
    if (isRefusal(rights)) return rights
    const read = foreignFile(() => this.#provider.readOffice(opened, protection.name))
    return isRefusal(read)
      ? read
      : new OfficeSession(this.#provider, read.snapshot, host, read.notes, {
          protection,
          rights,
          source: bytes.slice(),
        })
  }
}
