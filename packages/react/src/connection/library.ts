import {
  type DelimitedInput,
  artifactKinds,
  fileFormats,
  fileKindForName,
  fileKinds,
  type FileKind,
} from '@office/core'
import { Deferred, Effect, Schema } from 'effect'
import { startedInto } from '@office/draw/editor/effect'
import { Failure } from './failure.ts'
import type { Resource, Scope, Shelf } from './resource.ts'
import { Store } from './store.ts'
import { LibraryReader } from './library-reader.ts'
import { orAsksPassword, type AskToOpen } from './locked-files.ts'
import { type Work } from './page-runner.ts'
import type { Chosen, Wire } from './wire.ts'

export const editorKinds = artifactKinds
export type EditorKind = (typeof editorKinds)[number]
export type Extension = Exclude<EditorKind, FileKind>
export type EntryKind<E extends Extension = Extension> = FileKind | E | 'folder' | 'workspace'
export interface Lately {
  readonly at?: string | undefined
  readonly by?: string | undefined
  readonly review?: string | undefined
}
export interface Entry<E extends Extension = Extension> extends Lately {
  readonly id: string
  readonly kind: EntryKind<E>
  readonly title: string
}
export type Order = 'name' | 'newest'
export interface Known<E extends Extension = Extension> extends Entry<E> {
  readonly parent: string | undefined
}
export interface Listing<E extends Extension = Extension> {
  readonly entries: readonly Entry<E>[]
  readonly more: boolean
  readonly coming?: boolean
}
export interface Found<E extends Extension = Extension> extends Entry<E> {
  readonly place: string | undefined
  readonly text: string | undefined
}
export interface Uploaded {
  readonly id: string | undefined
  readonly draft: string | undefined
  readonly notes: readonly string[]
}
export interface Outcome {
  readonly approval: string | undefined
  readonly change?: string | undefined
}
export const outcomeOf = (address: string | undefined, change?: string): Outcome => ({
  approval: address === undefined ? undefined : decodeURIComponent(address.split('/').at(-1) ?? ''),
  ...(change === undefined ? {} : { change }),
})

interface Changed {
  readonly isAll: boolean
  readonly named: ReadonlySet<string>
}
const nothingChanged = (): Changed => ({ isAll: false, named: new Set() })
export const isFile = (kind: EntryKind): boolean => editorKinds.some((k) => k === kind)
export const acceptedEndings = (available: readonly Extension[] = []): string =>
  [...fileKinds.flatMap((kind) => fileFormats[kind].endings), ...available].map((ending) => '.' + ending).join(',')
export const kindOfName = (name: string, available: readonly Extension[] = []) =>
  available.find((kind) => name.toLowerCase().endsWith('.' + kind)) ?? fileKindForName(name)

const unsupported = (message: string): Failure => new Failure({ reason: 'unsupported', message })
const announced = Schema.Struct({ edits: Schema.Struct({ pdf: Schema.Unknown }) })
export class Library<E extends Extension = never> {
  readonly #kinds: readonly EntryKind<E>[]
  readonly #reader: LibraryReader<E>

  static forWorkspace<T extends Extension>(library: Library<T>) {
    return library.#forWorkspace()
  }
  #forWorkspace() {
    const known = (kind: EntryKind): Work<EntryKind<E>> => {
      const available = this.#kinds.find((candidate) => candidate === kind)
      return available === undefined
        ? Effect.fail(unsupported('This editor is not installed in this workspace'))
        : Effect.succeed(available)
    }
    const registered = (entry: Entry): Work<Entry<E>> => Effect.map(known(entry.kind), (kind) => ({ ...entry, kind }))
    return {
      known: this.known,
      order: this.order,
      workspaces: this.workspaces,
      inside: this.inside,
      bin: this.bin,
      shared: this.shared,
      found: this.found,
      path: this.path,
      entry: this.entry,
      workspaceOf: this.workspaceOf,
      refresh: this.refresh,
      upload: (file: Chosen, into: string | undefined, delimited: DelimitedInput | undefined, ask: AskToOpen) =>
        Effect.flatMap(this.#sent(file, into, delimited), ({ from, make }) =>
          orAsksPassword(this.#wire.calls, from, make, ask),
        ),
      compared: this.#compared,
      bringBack: this.bringBack,
      creation: this.#creation,
      create: (type: EditorKind | 'folder', title: string, into: string | undefined) =>
        Effect.flatMap(known(type), (kind) =>
          kind === 'workspace'
            ? Effect.fail(unsupported('Create a file or folder here'))
            : this.create(kind, title, into),
        ),
      rename: (entry: Entry, title: string, workspace: string) =>
        Effect.flatMap(registered(entry), (own) => this.rename(own, title, workspace)),
      copy: (entry: Entry, into: string | undefined) =>
        Effect.flatMap(registered(entry), (own) => this.copy(own, into)),
      move: (entries: readonly Entry[], into: string, workspace: string) =>
        Effect.flatMap(Effect.forEach(entries, registered), (own) => this.move(own, into, workspace)),
      moveToWorkspace: (entry: Entry, workspace: string) =>
        Effect.flatMap(registered(entry), (own) => this.moveToWorkspace(own, workspace)),
      remove: (entry: Entry) => Effect.flatMap(registered(entry), this.remove),
    }
  }
  readonly #creation: Resource<readonly Extension[]>
  readonly #wire: Wire
  readonly known: Store<ReadonlyMap<string, Known<E>>>
  readonly order = new Store<Order>('name')
  readonly workspaces: Resource<readonly Entry<E>[]>
  readonly inside: Shelf<Listing<E>>
  readonly bin: Resource<Listing<E>>
  readonly shared: Resource<Listing<E>>
  readonly found: Shelf<readonly Found<E>[]>
  readonly path: Shelf<readonly Entry<E>[]>
  #changed: Changed = nothingChanged()
  #asking: Deferred.Deferred<void> | undefined
  constructor(wire: Wire, scope: Scope, additional: readonly E[] = []) {
    this.#kinds = [...fileKinds, ...additional, 'folder', 'workspace']
    this.#wire = wire
    this.known = scope.store<ReadonlyMap<string, Known<E>>>(new Map())
    this.#reader = new LibraryReader(wire, this.#kinds, this.known, this.order)
    this.#creation = scope.resource<readonly Extension[]>(
      additional.length === 0
        ? Effect.succeed([])
        : wire.calls.send({ method: 'GET', path: '/v1/description' }).pipe(
            Effect.flatMap((answer) => wire.calls.read(answer, announced)),
            Effect.map(({ edits }) => additional.filter((kind) => edits[kind] !== undefined)),
          ),
    )
    this.workspaces = scope.resource(this.#reader.workspaces)
    this.bin = scope.resource<Listing<E>>(
      this.#reader.workspaces.pipe(
        Effect.flatMap((all) =>
          Effect.forEach(all, ({ id }) => this.#reader.pages(id, 'bin'), { concurrency: 'unbounded' }),
        ),
        Effect.map((all) => ({ entries: all.flatMap((one) => one.entries), more: all.some((one) => one.more) })),
      ),
    )
    this.shared = scope.resource<Listing<E>>(
      Effect.flatMap(this.#reader.workspaces, ([first]) =>
        first === undefined
          ? Effect.succeed<Listing<E>>({ entries: [], more: false })
          : this.#reader.pages(first.id, 'shared'),
      ),
      true,
    )
    this.inside = scope.shelf((id, soon) => this.#reader.list(id, soon), true)
    this.found = scope.shelf((query) => this.#reader.find(query))
    this.path = scope.shelf((id) => this.#reader.pathTo(id))
  }
  readonly entry = (id: string): Known<E> | undefined => {
    return this.known.view().get(id)
  }
  readonly workspaceOf = (id: string): string | undefined => {
    return this.#reader.pathKnown(id)?.[0]?.id
  }
  readonly learn = (entry: Entry<E>): void => {
    this.#reader.note([{ ...entry, parent: this.entry(entry.id)?.parent }])
  }
  readonly refresh: Effect.Effect<void> = Effect.suspend(() => this.#refresh(() => true))
  readonly changedIn = (workspaces: readonly string[]): Effect.Effect<void> =>
    Effect.suspend(() => {
      const { isAll, named } = this.#changed
      this.#changed = { isAll: isAll || workspaces.length === 0, named: new Set([...named, ...workspaces]) }
      if (this.#asking !== undefined) return Deferred.await(this.#asking)
      const end = Deferred.makeUnsafe<void>(),
        forget = Effect.sync(() => {
          this.#asking = undefined
        })
      this.#asking = end
      return startedInto(end, Effect.ensuring(this.#askAgain, forget))
    })
  readonly #askAgain = Effect.whileLoop({
    while: () => this.#changed.isAll || this.#changed.named.size > 0,
    body: () => {
      const { isAll, named } = this.#changed
      this.#changed = nothingChanged()
      return this.#refresh((id) => {
        const space = this.workspaceOf(id)
        return isAll || space === undefined || named.has(space)
      })
    },
    step: () => undefined,
  })
  readonly #refresh = (wanted: (id: string) => boolean): Effect.Effect<void> =>
    Effect.suspend(() => {
      const above = new Set(
        this.path.watched
          .filter(wanted)
          .flatMap((id) => (this.#reader.pathKnown(id) ?? []).slice(0, -1).map((entry) => entry.id)),
      )
      return Effect.andThen(
        Effect.all(
          [
            ...[this.workspaces, this.bin, this.shared].filter((list) => list.watched).map((list) => list.refresh),
            this.inside.refresh(wanted),
            this.found.refresh(),
            ...[...above].filter((id) => !this.inside.isWatched(id)).map((id) => Effect.ignore(this.#reader.list(id))),
          ],
          { concurrency: 'unbounded', discard: true },
        ),
        this.path.refresh(wanted),
      )
    })

  readonly create = (
    kind: FileKind | E | 'folder',
    title: string,
    into: string | undefined,
  ): Work<string | undefined> =>
    this.#wire.calls.act('create', { type: kind, title, ...(into === undefined ? {} : { in: into }) }).pipe(
      Effect.map((made) => {
        if (made.id !== undefined) this.#reader.note([{ id: made.id, kind, title, parent: made.in }])
        return made.id
      }),
      this.#thenRefreshed,
    )
  readonly upload = (file: Chosen, into: string | undefined, delimited?: DelimitedInput): Work<Uploaded> =>
    Effect.flatMap(this.#sent(file, into, delimited), ({ make }) => make)
  readonly #sent = (
    file: Chosen,
    into: string | undefined,
    delimited: DelimitedInput | undefined,
  ): Work<{ readonly from: string; readonly make: Work<Uploaded> }> =>
    Effect.suspend(() => {
      if (delimited !== undefined && !/\.(csv|tsv)$/i.test(file.name))
        return Effect.fail(new Failure({ reason: 'invalid', message: 'Choose a CSV or TSV file' }))
      const available = this.#creation.view()
      const requested = kindOfName(file.name, available.state === 'ready' ? available.value : [])
      const kind = this.#kinds.find((item) => item === requested)
      if (kind === undefined || kind === 'folder' || kind === 'workspace')
        return Effect.fail(unsupported(`${file.name} is not a supported file in this workspace`))
      const asCaller = this.#wire.calls.caller(),
        title = file.name.replace(/\.[^.]+$/, '')
      const make = (from: string): Work<Uploaded> =>
        this.#wire.calls
          .act('create', {
            type: kind,
            title,
            from,
            ...(delimited === undefined ? {} : { delimited }),
            ...(into === undefined ? {} : { in: into }),
          })
          .pipe(
            Effect.map((made) => {
              if (made.id !== undefined && !made.existed)
                this.#reader.note([{ id: made.id, kind, title, parent: made.in }])
              return { id: made.id, draft: made.draft, notes: made.notes ?? [] }
            }),
            this.#thenRefreshed,
            asCaller,
          )
      return Effect.map(asCaller(this.#wire.sendFile(file, into)), (from) => ({ from, make: make(from) }))
    })
  readonly copy = (entry: Entry<E>, into: string | undefined): Work<Outcome> => {
    const kind = editorKinds.find((k) => k === entry.kind)
    if (kind === undefined) return Effect.fail(unsupported('Only files can be copied'))
    return this.#wire.calls
      .act('create', {
        type: kind,
        title: `${entry.title} (copy)`.slice(0, 255),
        from: entry.id,
        ...(into === undefined ? {} : { in: into }),
      })
      .pipe(
        this.#thenRefreshed,
        Effect.map((made) => outcomeOf(made.approvalUrl)),
      )
  }
  readonly #compared = (left: string, right: Entry, title: string): Work<string | undefined> => {
    const content = { type: 'document', title: title.slice(0, 255), from: left, comparedWith: right.id } as const
    return this.#wire.calls.act('create', content).pipe(
      this.#thenRefreshed,
      Effect.map(({ id }) => id),
    )
  }
  readonly rename = (entry: Entry<E>, title: string, workspace: string): Work<Outcome> =>
    Effect.map(
      isFile(entry.kind)
        ? this.#edit(entry.id, { edit: 'rename', title })
        : this.#edit(workspace, { edit: 'renameFolder', id: entry.id, name: title }),
      (outcome) => {
        if (outcome.approval === undefined) this.learn({ ...entry, title })
        return outcome
      },
    )
  readonly move = (entries: readonly Entry<E>[], into: string, workspace: string): Work<Outcome> =>
    this.#edit(workspace, { edit: 'moveItems', ids: entries.map((entry) => entry.id), in: into })
  readonly moveToWorkspace = (entry: Entry<E>, workspace: string): Work<Outcome> =>
    this.#wire.calls.act('share', { id: entry.id, change: { kind: 'move', to: workspace } }).pipe(
      this.#thenRefreshed,
      Effect.map((reply) => outcomeOf(reply.approvalUrl)),
    )
  readonly remove = (entry: Entry<E>): Work<Outcome> =>
    this.#wire.calls.act('delete', { id: entry.id }).pipe(
      this.#thenRefreshed,
      Effect.map((reply) => outcomeOf(reply.approvalUrl, reply.change)),
    )
  readonly bringBack = (id: string): Work<Outcome> =>
    this.#wire.calls.act('restore', { id, baseRevision: 0 }).pipe(
      this.#thenRefreshed,
      Effect.map((reply) => outcomeOf(reply.approvalUrl)),
    )

  readonly #thenRefreshed = <T>(work: Work<T>): Work<T> => Effect.tap(work, () => this.refresh)
  readonly #edit = (id: string, edit: { readonly edit: string; readonly [field: string]: unknown }): Work<Outcome> =>
    this.#wire.calls.act('fetch', { id, what: id.startsWith('w_') ? 'items' : 'outline', limit: 1 }).pipe(
      Effect.flatMap(({ request, seen, revision }) =>
        this.#wire.calls.act('edit', { id, request, seen: [seen], baseRevision: revision, edits: [edit] }),
      ),
      this.#thenRefreshed,
      Effect.map((reply) => outcomeOf(reply.approvalUrl, reply.change)),
    )
}
