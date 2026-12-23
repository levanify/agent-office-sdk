import {
  type DelimitedInput,
  artifactKinds,
  fileFormats,
  fileKindForName,
  fileKinds,
  type FileKind,
} from '@office/core'
import { z } from 'zod'
import { Calls } from './calls.ts'
import { Failure } from './failure.ts'
import type { Resource, Scope, Shelf } from './resource.ts'
import { Store } from './store.ts'
import { orAsksPassword, type AskToOpen } from './locked-files.ts'
import type { Chosen, Wire } from './wire.ts'

export const editorKinds = artifactKinds
export type EditorKind = (typeof editorKinds)[number]
export type Extension = Exclude<EditorKind, FileKind>
export type EntryKind<E extends Extension = Extension> = FileKind | E | 'folder' | 'workspace'
interface Lately {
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
const most = 2_000
const onePage = 500
const mostLooked = 200
export const isFile = (kind: EntryKind): boolean => editorKinds.some((k) => k === kind)
const uploadTypes = (available: readonly Extension[]) =>
  available.filter((kind) => kind === 'records' || kind === 'pdf')
export const acceptedEndings = (available: readonly Extension[] = []): string =>
  [...fileKinds.flatMap((kind) => fileFormats[kind].endings), ...uploadTypes(available)]
    .map((ending) => '.' + ending)
    .join(',')
export const kindOfName = (name: string, available: readonly Extension[] = []) =>
  uploadTypes(available).find((kind) => name.toLowerCase().endsWith('.' + kind)) ?? fileKindForName(name)

const names = z.array(z.object({ name: z.string() })).optional()
const announced = z.object({ edits: z.object({ board: names, records: names, pdf: names }) })
export class Library<E extends Extension = never> {
  readonly #kinds: readonly EntryKind<E>[]
  readonly #entriesFrom = (
    items: readonly (Lately & { readonly id: string; readonly type: string; readonly title: string })[],
  ): readonly Entry<E>[] =>
    items.flatMap(({ id, type, title, at, by, review }) => {
      const kind = this.#kinds.find((kind) => kind === type)
      return kind === undefined ? [] : [{ id, kind, title, at, by, review }]
    })

  static forWorkspace<T extends Extension>(library: Library<T>) {
    return library.#forWorkspace()
  }
  #forWorkspace() {
    const requireKind = (kind: EntryKind): EntryKind<E> => {
      const available = this.#kinds.find((candidate) => candidate === kind)
      if (available === undefined) throw new Failure('unsupported', 'This editor is not installed in this workspace')
      return available
    }
    const registered = (entry: Entry): Entry<E> => ({ ...entry, kind: requireKind(entry.kind) })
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
      upload: async (file: Chosen, into: string | undefined, delimited: DelimitedInput | undefined, ask: AskToOpen) => {
        const { from, make } = await this.#sent(file, into, delimited)
        return orAsksPassword(this.#wire.calls, from, make, ask)
      },
      compared: this.#compared,
      bringBack: this.bringBack,
      creation: this.#creation,
      create: async (type: EditorKind | 'folder', title: string, into: string | undefined) => {
        const kind = requireKind(type)
        if (kind === 'workspace') throw new Failure('unsupported', 'Create a file or folder here')
        return this.create(kind, title, into)
      },
      rename: async (entry: Entry, title: string, workspace: string) =>
        this.rename(registered(entry), title, workspace),
      copy: async (entry: Entry, into: string | undefined) => this.copy(registered(entry), into),
      move: async (entries: readonly Entry[], into: string, workspace: string) =>
        this.move(entries.map(registered), into, workspace),
      moveToWorkspace: async (entry: Entry, workspace: string) => this.moveToWorkspace(registered(entry), workspace),
      remove: async (entry: Entry) => this.remove(registered(entry)),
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
  #asking: Promise<void> | undefined
  constructor(wire: Wire, scope: Scope, additional: readonly E[] = []) {
    this.#kinds = [...fileKinds, ...additional, 'folder', 'workspace']
    this.#wire = wire
    this.#creation = scope.resource<readonly Extension[]>(async () => {
      if (additional.length === 0) return []
      const answer = await wire.calls.send({ method: 'GET', path: '/v1/description' })
      const { edits } = await wire.calls.read(answer, announced)
      return additional.filter((kind) =>
        kind === 'pdf'
          ? edits.pdf !== undefined
          : edits[kind]?.some(({ name }) => name === (kind === 'board' ? 'addFrame' : 'createTable')) === true,
      )
    })
    this.known = scope.store<ReadonlyMap<string, Known<E>>>(new Map())
    this.workspaces = scope.resource(() => this.#workspaces())
    this.bin = scope.resource<Listing<E>>(async () => {
      const all = await Promise.all((await this.#workspaces()).map(({ id }) => this.#pages(id, 'bin')))
      return { entries: all.flatMap((one) => one.entries), more: all.some((one) => one.more) }
    })
    this.shared = scope.resource<Listing<E>>(async () => {
      const [first] = await this.#workspaces()
      return first === undefined ? { entries: [], more: false } : this.#pages(first.id, 'shared')
    }, true)
    this.inside = scope.shelf((id, soon) => this.#list(id, soon), true)
    this.found = scope.shelf((query) => this.#find(query))
    this.path = scope.shelf((id) => this.#pathTo(id))
  }
  readonly entry = (id: string): Known<E> | undefined => {
    return this.known.view().get(id)
  }
  readonly workspaceOf = (id: string): string | undefined => {
    return this.#pathKnown(id)?.[0]?.id
  }
  readonly learn = (entry: Entry<E>): void => {
    this.#note([{ ...entry, parent: this.entry(entry.id)?.parent }])
  }
  readonly refresh = async (): Promise<void> => {
    await this.#refresh(() => true)
  }
  readonly changedIn = (workspaces: readonly string[]): Promise<void> => {
    const { isAll, named } = this.#changed
    this.#changed = { isAll: isAll || workspaces.length === 0, named: new Set([...named, ...workspaces]) }
    return (this.#asking ??= this.#askAgain().finally(() => {
      this.#asking = undefined
    }))
  }
  async #askAgain(): Promise<void> {
    while (this.#changed.isAll || this.#changed.named.size > 0) {
      const { isAll, named } = this.#changed
      this.#changed = nothingChanged()
      await this.#refresh((id) => {
        const space = this.workspaceOf(id)
        return isAll || space === undefined || named.has(space)
      })
    }
  }
  async #refresh(wanted: (id: string) => boolean): Promise<void> {
    const above = new Set(
      this.path.watched
        .filter(wanted)
        .flatMap((id) => (this.#pathKnown(id) ?? []).slice(0, -1).map((entry) => entry.id)),
    )
    await Promise.all([
      ...[this.workspaces, this.bin, this.shared].filter((list) => list.watched).map((list) => list.refresh()),
      this.inside.refresh(wanted),
      this.found.refresh(),
      ...[...above].filter((id) => !this.inside.isWatched(id)).map((id) => this.#list(id)),
    ])
    await this.path.refresh(wanted)
  }

  readonly create = async (
    kind: FileKind | E | 'folder',
    title: string,
    into: string | undefined,
  ): Promise<string | undefined> => {
    const made = await this.#wire.calls.act('create', {
      type: kind,
      title,
      ...(into === undefined ? {} : { in: into }),
    })
    if (made.id !== undefined) this.#note([{ id: made.id, kind, title, parent: made.in }])
    await this.refresh()
    return made.id
  }
  readonly upload = async (file: Chosen, into: string | undefined, delimited?: DelimitedInput): Promise<Uploaded> =>
    (await this.#sent(file, into, delimited)).make()
  async #sent(file: Chosen, into: string | undefined, delimited: DelimitedInput | undefined) {
    if (delimited !== undefined && !/\.(csv|tsv)$/i.test(file.name))
      throw new Failure('invalid', 'Choose a CSV or TSV file')
    const available = this.#creation.view()
    const requested = kindOfName(file.name, available.state === 'ready' ? available.value : [])
    const kind = this.#kinds.find((item) => item === requested)
    if (kind === undefined || kind === 'folder' || kind === 'workspace')
      throw new Failure('unsupported', `${file.name} is not a supported file in this workspace`)
    const { check } = Calls.callerOf(this.#wire.calls)
    const from = await this.#wire.sendFile(file, into),
      title = file.name.replace(/\.[^.]+$/, '')
    check()
    const make = async (): Promise<Uploaded> => {
      const made = await this.#wire.calls.act('create', {
        type: kind,
        title,
        from,
        ...(delimited === undefined ? {} : { delimited }),
        ...(into === undefined ? {} : { in: into }),
      })
      check()
      if (made.id !== undefined && !made.existed) this.#note([{ id: made.id, kind, title, parent: made.in }])
      await this.refresh()
      check()
      return { id: made.id, draft: made.draft, notes: made.notes ?? [] }
    }
    return { from, make }
  }
  readonly copy = async (entry: Entry<E>, into: string | undefined): Promise<Outcome> => {
    const kind = editorKinds.find((k) => k === entry.kind)
    if (kind === undefined) throw new Failure('unsupported', 'Only files can be copied')
    const made = await this.#wire.calls.act('create', {
      type: kind,
      title: `${entry.title} (copy)`.slice(0, 255),
      from: entry.id,
      ...(into === undefined ? {} : { in: into }),
    })
    await this.refresh()
    return outcomeOf(made.approvalUrl)
  }
  readonly #compared = async (left: string, right: Entry, title: string): Promise<string | undefined> => {
    const content = { type: 'document', title: title.slice(0, 255), from: left, comparedWith: right.id } as const,
      { id } = await this.#wire.calls.act('create', content)
    await this.refresh()
    return id
  }
  readonly rename = async (entry: Entry<E>, title: string, workspace: string): Promise<Outcome> => {
    const outcome = await (isFile(entry.kind)
      ? this.#edit(entry.id, { edit: 'rename', title })
      : this.#edit(workspace, { edit: 'renameFolder', id: entry.id, name: title }))
    if (outcome.approval === undefined) this.learn({ ...entry, title })
    return outcome
  }
  readonly move = (entries: readonly Entry<E>[], into: string, workspace: string): Promise<Outcome> =>
    this.#edit(workspace, { edit: 'moveItems', ids: entries.map((entry) => entry.id), in: into })
  readonly moveToWorkspace = async (entry: Entry<E>, workspace: string): Promise<Outcome> => {
    const reply = await this.#wire.calls.act('share', { id: entry.id, change: { kind: 'move', to: workspace } })
    await this.refresh()
    return outcomeOf(reply.approvalUrl)
  }
  readonly remove = async (entry: Entry<E>): Promise<Outcome> => {
    const reply = await this.#wire.calls.act('delete', { id: entry.id })
    await this.refresh()
    return outcomeOf(reply.approvalUrl, reply.change)
  }
  readonly bringBack = async (id: string): Promise<Outcome> => {
    const reply = await this.#wire.calls.act('restore', { id, baseRevision: 0 })
    await this.refresh()
    return outcomeOf(reply.approvalUrl)
  }

  async #edit(id: string, edit: { readonly edit: string; readonly [field: string]: unknown }): Promise<Outcome> {
    const { request, seen, revision } = await this.#wire.calls.act('fetch', {
      id,
      what: id.startsWith('w_') ? 'items' : 'outline',
      limit: 1,
    })
    const reply = await this.#wire.calls.act('edit', {
      id,
      request,
      seen: [seen],
      baseRevision: revision,
      edits: [edit],
    })
    await this.refresh()
    return outcomeOf(reply.approvalUrl, reply.change)
  }
  async #workspaces(): Promise<readonly Entry<E>[]> {
    return this.#known(
      undefined,
      this.#entriesFrom((await this.#wire.calls.act('search', { limit: 1 })).results).filter(
        (entry) => entry.kind === 'workspace',
      ),
    )
  }
  async #pages(
    id: string,
    place?: 'bin' | 'shared',
    soon?: (entries: readonly Entry<E>[]) => void,
  ): Promise<Listing<E>> {
    const entries: Entry<E>[] = []
    for (let after: string | undefined; ;) {
      const reply = await this.#wire.calls.act('fetch', {
        id,
        what: 'items',
        limit: onePage,
        ...(place === undefined ? {} : { place }),
        ...(after === undefined ? {} : { after }),
      })
      entries.push(...this.#entriesFrom(reply.items ?? []))
      after = reply.next
      if (after === undefined || entries.length >= most) return { entries, more: after !== undefined }
      if (entries.length === onePage) soon?.([...entries])
    }
  }
  async #list(id: string, soon?: (part: Listing<E>) => void): Promise<Listing<E>> {
    const { entries, more } = await this.#pages(id, undefined, (first) => {
      if (this.order.view() === 'name') soon?.({ entries: this.#known(id, first), more: false, coming: true })
    })
    if (!more)
      this.#note(
        [...this.known.view().values()]
          .filter((entry) => entry.parent === id && !entries.some((e) => e.id === entry.id))
          .map((entry) => ({ ...entry, parent: undefined })),
      )
    return { entries: this.#known(id, entries), more }
  }
  async #find(query: string): Promise<readonly Found<E>[]> {
    const { results } = await this.#wire.calls.act('search', { query, limit: 50 })
    return results.flatMap(({ type, ...found }) => {
      const kind = this.#kinds.find((kind) => kind === type)
      return kind === undefined ? [] : [{ ...found, kind, place: found.place, text: found.text }]
    })
  }
  async #pathTo(id: string): Promise<readonly Entry<E>[]> {
    const known = this.#pathKnown(id)
    if (known !== undefined) return known
    let open: readonly Entry<E>[] = await this.#workspaces()
    for (let looked = 0; looked < mostLooked && open.length > 0; looked += open.length) {
      const lists = await Promise.all(open.map((entry) => this.#list(entry.id))),
        found = this.#pathKnown(id)
      if (found !== undefined) return found
      open = lists.flatMap((list) => list.entries.filter((entry) => entry.kind === 'folder'))
    }
    return []
  }
  #pathKnown(id: string): readonly Entry<E>[] | undefined {
    let at = this.entry(id),
      path: readonly Entry<E>[] = []
    while (at !== undefined) {
      path = [at, ...path]
      if (at.kind === 'workspace') return path
      at = at.parent === undefined ? undefined : this.entry(at.parent)
    }
    return undefined
  }
  #known(parent: string | undefined, entries: readonly Entry<E>[]): readonly Entry<E>[] {
    this.#note(entries.map((entry) => ({ ...entry, parent })))
    return entries
  }
  #note(entries: readonly Known<E>[]): void {
    const before = this.known.view(),
      fresh = entries.filter((entry) => {
        const old = before.get(entry.id)
        return old?.title !== entry.title || old.parent !== entry.parent || old.kind !== entry.kind
      })
    if (fresh.length > 0)
      this.known.put(new Map([...before, ...fresh.map((entry): [string, Known<E>] => [entry.id, entry])]))
  }
}
