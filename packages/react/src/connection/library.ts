import { fileFormats, fileKindForName, fileKinds, artifactKinds, type ArtifactKind } from '@office/core'
import { z } from 'zod'
import { Calls } from './calls.ts'
import { Failure } from './failure.ts'
import type { Resource, Scope, Shelf } from './resource.ts'
import { Store } from './store.ts'
import type { Chosen, Wire } from './wire.ts'

export type EntryKind = ArtifactKind | 'folder' | 'workspace'
interface Lately {
  readonly at?: string | undefined
  readonly by?: string | undefined
  readonly review?: string | undefined
}
export interface Entry extends Lately {
  readonly id: string
  readonly kind: EntryKind
  readonly title: string
}
export type Order = 'name' | 'newest'
export interface Known extends Entry {
  readonly parent: string | undefined
}
export interface Listing {
  readonly entries: readonly Entry[]
  readonly more: boolean
  readonly coming?: boolean
}
export interface Found extends Entry {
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
}
export const outcomeOf = (address: string | undefined): Outcome => ({
  approval: address === undefined ? undefined : decodeURIComponent(address.split('/').at(-1) ?? ''),
})

interface Changed {
  readonly isAll: boolean
  readonly named: ReadonlySet<string>
}
const nothingChanged = (): Changed => ({ isAll: false, named: new Set() })
const most = 2_000
const onePage = 500
const mostLooked = 200
const entryKinds: readonly EntryKind[] = [...artifactKinds, 'folder', 'workspace']
const kindOf = (word: string): EntryKind | undefined => entryKinds.find((kind) => kind === word)
const entriesFrom = (
  items: readonly (Lately & { readonly id: string; readonly type: string; readonly title: string })[],
): readonly Entry[] =>
  items.flatMap(({ id, type, title, at, by, review }) => {
    const kind = kindOf(type)
    return kind === undefined ? [] : [{ id, kind, title, at, by, review }]
  })
export const isFile = (kind: EntryKind): boolean => artifactKinds.some((k) => k === kind)
export const acceptedEndings = (): string =>
  fileKinds.flatMap((kind) => fileFormats[kind].endings.map((ending) => `.${ending}`)).join(',')
export const kindOfName = fileKindForName

const announced = z.object({ edits: z.object({ board: z.array(z.object({ name: z.string() })).optional() }) })
export class Library {
  readonly boardCreation: Resource<boolean>
  readonly #wire: Wire
  readonly known: Store<ReadonlyMap<string, Known>>
  readonly order = new Store<Order>('name')
  readonly workspaces: Resource<readonly Entry[]>
  readonly inside: Shelf<Listing>
  readonly bin: Resource<Listing>
  readonly shared: Resource<Listing>
  readonly found: Shelf<readonly Found[]>
  readonly path: Shelf<readonly Entry[]>
  #changed: Changed = nothingChanged()
  #asking: Promise<void> | undefined
  constructor(wire: Wire, scope: Scope) {
    this.#wire = wire
    this.boardCreation = scope.resource(async () => {
      const answer = await wire.calls.send({ method: 'GET', path: '/v1/description' })
      const { edits } = await wire.calls.read(answer, announced)
      return edits.board?.some(({ name }) => name === 'addFrame') === true
    })
    this.known = scope.store<ReadonlyMap<string, Known>>(new Map())
    this.workspaces = scope.resource(() => this.#workspaces())
    this.bin = scope.resource<Listing>(async () => {
      const all = await Promise.all((await this.#workspaces()).map(({ id }) => this.#pages(id, 'bin')))
      return { entries: all.flatMap((one) => one.entries), more: all.some((one) => one.more) }
    })
    this.shared = scope.resource<Listing>(async () => {
      const [first] = await this.#workspaces()
      return first === undefined ? { entries: [], more: false } : this.#pages(first.id, 'shared')
    }, true)
    this.inside = scope.shelf((id, soon) => this.#list(id, soon), true)
    this.found = scope.shelf((query) => this.#find(query))
    this.path = scope.shelf((id) => this.#pathTo(id))
  }
  entry(id: string): Known | undefined {
    return this.known.view().get(id)
  }
  workspaceOf(id: string): string | undefined {
    return this.#pathKnown(id)?.[0]?.id
  }
  learn(entry: Entry): void {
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
    kind: ArtifactKind | 'folder',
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
  readonly upload = async (file: Chosen, into: string | undefined): Promise<Uploaded> => {
    const kind = kindOfName(file.name)
    if (kind === undefined)
      throw new Failure('unsupported', `${file.name} is not an Excel, PowerPoint, Word or CSV file`)
    const { check } = Calls.callerOf(this.#wire.calls)
    const from = await this.#wire.sendFile(file, into),
      title = file.name.replace(/\.[^.]+$/, '')
    check()
    const made = await this.#wire.calls.act('create', {
      type: kind,
      title,
      from,
      ...(into === undefined ? {} : { in: into }),
    })
    check()
    if (made.id !== undefined && !made.existed) this.#note([{ id: made.id, kind, title, parent: made.in }])
    await this.refresh()
    check()
    return { id: made.id, draft: made.draft, notes: made.notes ?? [] }
  }
  readonly copy = async (entry: Entry, into: string | undefined): Promise<Outcome> => {
    const kind = artifactKinds.find((k) => k === entry.kind)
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
  readonly rename = async (entry: Entry, title: string, workspace: string): Promise<Outcome> => {
    const outcome = await (isFile(entry.kind)
      ? this.#edit(entry.id, { edit: 'rename', title })
      : this.#edit(workspace, { edit: 'renameFolder', id: entry.id, name: title }))
    if (outcome.approval === undefined) this.learn({ ...entry, title })
    return outcome
  }
  readonly move = (entries: readonly Entry[], into: string, workspace: string): Promise<Outcome> =>
    this.#edit(workspace, { edit: 'moveItems', ids: entries.map((entry) => entry.id), in: into })
  readonly moveToWorkspace = async (entry: Entry, workspace: string): Promise<Outcome> => {
    const reply = await this.#wire.calls.act('share', { id: entry.id, change: { kind: 'move', to: workspace } })
    await this.refresh()
    return outcomeOf(reply.approvalUrl)
  }
  readonly remove = async (entry: Entry): Promise<Outcome> => {
    const reply = await this.#wire.calls.act('delete', { id: entry.id })
    await this.refresh()
    return outcomeOf(reply.approvalUrl)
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
    return outcomeOf(reply.approvalUrl)
  }
  async #workspaces(): Promise<readonly Entry[]> {
    return this.#known(
      undefined,
      entriesFrom((await this.#wire.calls.act('search', { limit: 1 })).results).filter(
        (entry) => entry.kind === 'workspace',
      ),
    )
  }
  async #pages(id: string, place?: 'bin' | 'shared', soon?: (entries: readonly Entry[]) => void): Promise<Listing> {
    const entries: Entry[] = []
    for (let after: string | undefined; ;) {
      const reply = await this.#wire.calls.act('fetch', {
        id,
        what: 'items',
        limit: onePage,
        ...(place === undefined ? {} : { place }),
        ...(after === undefined ? {} : { after }),
      })
      entries.push(...entriesFrom(reply.items ?? []))
      after = reply.next
      if (after === undefined || entries.length >= most) return { entries, more: after !== undefined }
      if (entries.length === onePage) soon?.([...entries])
    }
  }
  async #list(id: string, soon?: (part: Listing) => void): Promise<Listing> {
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
  async #find(query: string): Promise<readonly Found[]> {
    const { results } = await this.#wire.calls.act('search', { query, limit: 50 })
    return results.flatMap(({ type, ...found }) => {
      const kind = kindOf(type)
      return kind === undefined ? [] : [{ ...found, kind, place: found.place, text: found.text }]
    })
  }
  async #pathTo(id: string): Promise<readonly Entry[]> {
    const known = this.#pathKnown(id)
    if (known !== undefined) return known
    let open: readonly Entry[] = await this.#workspaces()
    for (let looked = 0; looked < mostLooked && open.length > 0; looked += open.length) {
      const lists = await Promise.all(open.map((entry) => this.#list(entry.id))),
        found = this.#pathKnown(id)
      if (found !== undefined) return found
      open = lists.flatMap((list) => list.entries.filter((entry) => entry.kind === 'folder'))
    }
    return []
  }
  #pathKnown(id: string): readonly Entry[] | undefined {
    let at = this.entry(id),
      path: readonly Entry[] = []
    while (at !== undefined) {
      path = [at, ...path]
      if (at.kind === 'workspace') return path
      at = at.parent === undefined ? undefined : this.entry(at.parent)
    }
    return undefined
  }
  #known(parent: string | undefined, entries: readonly Entry[]): readonly Entry[] {
    this.#note(entries.map((entry) => ({ ...entry, parent })))
    return entries
  }
  #note(entries: readonly Known[]): void {
    const before = this.known.view(),
      fresh = entries.filter((entry) => {
        const old = before.get(entry.id)
        return old?.title !== entry.title || old.parent !== entry.parent || old.kind !== entry.kind
      })
    if (fresh.length > 0)
      this.known.put(new Map([...before, ...fresh.map((entry): [string, Known] => [entry.id, entry])]))
  }
}
