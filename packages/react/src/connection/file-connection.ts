import {
  readAs,
  refuse,
  PersonId,
  UserText,
  type ArtifactKind,
  type FileKind,
  type Attempt,
  type Draft,
  type Drafting,
  type FileHost,
  type Lost,
  type LocalCopy,
  type RawEdit,
} from '@office/core'
import { Result, Schema } from 'effect'
import type { HasMargin } from '@office/draw'
import { PersonPages } from './person-pages.ts'
import { EditContext } from './edit-context.ts'
import { standing, type Finished } from './standing.ts'
import type { Wire } from './wire.ts'
import { FileSession } from './file-session.ts'
import type { CitedPage, FileParts, WorkHost, WorkView } from './work-host.ts'
export type { CitedPage, Ended, FileParts, WorkHost, WorkView } from './work-host.ts'
const mostSeldom = 120
const revisionGrace = 1_500
const uploaded = 'up_'
const pageIn = (place: string | undefined): number | undefined => {
  const [, page] = /^page (\d+)$/.exec(place ?? '') ?? []
  return page === undefined ? undefined : Number(page)
}

const Reviewed = Schema.Struct({
  links: Schema.Tuple([Schema.String]),
  sourceRevisions: Schema.Tuple([Schema.Struct({ artifact: Schema.String, revision: Schema.Int })]),
})
function tableScope(
  reader: HasMargin,
  at: string,
  reviewed?: { readonly artifact: string; readonly revision: number },
): string | undefined {
  const links = reader.margin.links.filter((l) => l.at.startsWith(at + '/'))
  if (links.length === 0 || (reviewed !== undefined && links.some((l) => l.artifact !== reviewed.artifact)))
    return undefined
  return JSON.stringify([at, links.map((l) => [l.id, l.artifact, l.address, reviewed?.revision ?? l.revision])])
}
function refreshScope(reader: HasMargin, edits: readonly RawEdit[]): string | undefined {
  if (edits.length !== 1 || edits[0]?.edit !== 'updateLinks') return undefined
  const found = readAs(Reviewed, edits[0])
  return Result.isSuccess(found)
    ? tableScope(reader, found.success.links[0], found.success.sourceRevisions[0])
    : undefined
}

export class FileConnection<
  Reader extends HasMargin,
  Writer extends Reader,
  K extends ArtifactKind = FileKind,
> implements WorkHost<Reader, K> {
  readonly #parts: FileParts<Reader, Writer, K>
  readonly #wire: Wire
  readonly #listeners = new Set<() => void>()
  readonly #context: EditContext
  #notices: readonly { readonly id: string; readonly message: string }[] = []
  #noticed = 0
  #goTo: { readonly place: string; readonly turn: number } | undefined
  #source: CitedPage | undefined
  #place: string | undefined
  #placeSent: string | undefined
  #placeAt: string | undefined
  #placing = false
  #sending = 0
  #confirmation: (() => void) | undefined
  #whenFinished: readonly ((end: Finished) => void)[] = []
  #view: WorkView<Reader, K>

  #greeted = false
  readonly #session: FileSession<Reader, Writer>
  constructor(parts: FileParts<Reader, Writer, K>) {
    this.#parts = parts
    this.#wire = parts.wire
    this.#context = new EditContext(parts.me.id, parts.me.name)

    this.#session = new FileSession(parts, {
      changed: () => {
        this.#changed()
      },
      tell: (message) => {
        this.#tell(message)
      },
      greeted: () => {
        this.#greeted = true
        this.#placeSent = undefined
        this.#sayPlace()
      },
      make: (edits, says, since) => this.#make(edits, says, since),
    })
    this.#view = this.#look()
    this.#session.line.dial()
  }

  readonly subscribe = (listener: () => void): (() => void) => {
    this.#listeners.add(listener)
    return () => {
      this.#listeners.delete(listener)
    }
  }
  readonly view = (): WorkView<Reader, K> => this.#view
  readonly edit = (
    edits: readonly RawEdit[],
    says: string,
    since = this.#session.copy.revision,
  ): Attempt | undefined => {
    const made = this.#make(edits, says, since)
    return typeof made === 'string' ? undefined : made
  }
  readonly begin = (drafting: Drafting): Draft => this.#session.drafts.begin(drafting)
  readonly typeAgain = (lost: Lost): Attempt | undefined => {
    const made = this.#change((changeId) => this.#session.copy.again(lost.edits, changeId, lost.says))
    if (typeof made !== 'string') return made
    this.forget(String(lost.turn))
    return undefined
  }
  readonly undo = (): Promise<void> => this.#session.steps.undo()
  #currentRefresh(at: string, file = this.view()): string | undefined {
    return file.kind === 'deck' &&
      file.canUndo &&
      (file.role === 'editor' || file.role === 'owner') &&
      !file.signed &&
      file.waiting === 0 &&
      file.unfinished === 0 &&
      file.ended === undefined
      ? tableScope(file.reader, at)
      : undefined
  }
  #revertRefresh(at: string, snapshot: WorkView<Reader, K>): (() => Promise<void>) | undefined {
    const scope = this.#currentRefresh(at, snapshot)
    if (scope === undefined) return undefined
    const take = this.#session.steps.undoFor(scope)
    if (take === undefined) return undefined
    return () => (this.#currentRefresh(at) === scope ? take() : Promise.resolve())
  }
  readonly redo = (): Promise<void> => this.#session.steps.redo()
  readonly here = (place: string): void => {
    this.#place = place
    this.#placeAt = undefined
    this.#sayAddress()
    if (this.#placing) return
    this.#placing = true
    this.#session.life.after(mostSeldom, () => {
      this.#placing = false
      this.#sayPlace()
    })
  }
  readonly ask: FileHost<Reader>['ask'] = (action, input, reply) =>
    this.#wire.calls.ask(
      action,
      action === 'session' && input['changeId'] === undefined
        ? { ...input, changeId: this.#wire.calls.freshChangeId() }
        : input,
      reply,
      this.#session.lastConnection,
    )
  readonly sendFile: FileHost<Reader>['sendFile'] = async (file) => {
    this.#sending++
    this.#changed()
    try {
      return await this.#wire.sendFile(file)
    } finally {
      this.#sending--
      this.#changed()
    }
  }
  get memberDirectory(): FileHost<Reader>['memberDirectory'] {
    if (!this.#parts.snapshot.ownerControls || this.#session.may !== 'owner') return undefined
    return async () => {
      const { people } = await new PersonPages(this.#wire.calls).people()
      return this.#session.may === 'owner'
        ? people.map(({ id, name }) => ({ id: Schema.decodeUnknownSync(PersonId)(id), name }))
        : []
    }
  }
  readonly canDo = (edit: string): boolean => this.#parts.serverDoes?.has(edit) ?? true
  readonly openFile = (id: string, place?: string): void => {
    if (id.startsWith(uploaded)) this.showSource({ id, page: pageIn(place) })
    else this.#parts.openFile(id, place)
  }
  readonly showSource = (source: CitedPage | undefined): void => {
    this.#source = source
    this.#changed()
  }
  readonly goTo = (place: string): void => {
    this.#goTo = { place: this.#session.copy.reader.anchorFor(place) ?? place, turn: (this.#goTo?.turn ?? 0) + 1 }
    this.#changed()
  }
  readonly forget = (id: string): void => {
    if (id === 'recovery') this.#session.journal?.dismiss()
    this.#session.dismissLost(id)
    this.#notices = this.#notices.filter((notice) => notice.id !== id)
    this.#changed()
  }
  readonly forgetKept = (): void => {
    this.#session.forgetKept()
    this.#changed()
  }
  readonly endSignature = async (): Promise<void> => {
    await this.#wire.calls.act(
      'decide',
      { id: this.#parts.id, decisions: [{ item: 'signature', choice: 'end' }] },
      this.#session.lastConnection,
    )
  }
  readonly finish = (): Promise<Finished> => {
    this.#session.drafts.finish()
    return new Promise((go) => {
      this.#whenFinished = [...this.#whenFinished, go]
      this.#letFinish()
    })
  }
  readonly refresh = (): void => {
    if (this.#session.ended === undefined) this.#session.line.dial()
  }
  readonly close = (): void => {
    this.#session.stop()
    this.#listeners.clear()
    const go = this.#whenFinished
    this.#whenFinished = []
    for (const each of go) each({ done: false, why: 'This file was closed' })
  }
  #letFinish(): void {
    const now = standing({
        ...this.#view,
        says: this.#session.title,
        isRefused:
          this.#session.lost.length > 0 || this.#session.drafts.kept.some((kept) => kept.message !== undefined),
      }),
      go = this.#whenFinished
    if (now === undefined || go.length === 0) return
    this.#whenFinished = []
    for (const each of go) each(now)
  }

  #sayAddress(): void {
    const at = this.#place === undefined || !this.#session.isOpen ? undefined : this.#addressOf(this.#place)
    if (at === undefined || at === this.#placeAt) return
    this.#placeAt = at
    this.#parts.placed(at)
  }
  #addressOf(place: string): string {
    const parts = place.split('/')
    for (let of = parts.length; of > 0; of--) {
      const address = this.#session.copy.reader.addressOf(
        Schema.decodeUnknownSync(UserText)(parts.slice(0, of).join('/')),
      )
      if (address !== undefined) return address
    }
    return place
  }
  #make(edits: readonly RawEdit[], says: string, since: number): string | Attempt {
    return this.#change(
      (changeId) => this.#session.copy.edit(edits, this.#context.fresh(), changeId, says, since),
      (changeId) => {
        this.#session.work.add(
          changeId,
          edits,
          says,
          since,
          this.#session.copy.waiting.map((w) => w.changeId),
        )
      },
      this.#parts.kind === 'deck' ? refreshScope(this.#session.copy.reader, edits) : undefined,
    )
  }
  #change(
    make: (changeId: string) => ReturnType<LocalCopy<Reader, Writer>['again']>,
    otherwise?: (changeId: string) => void,
    scope?: string,
  ): string | Attempt {
    if (this.#session.journal?.pending === true)
      return { index: 0, refusal: refuse('changed_since', 'Wait for the pending changes to finish before editing') }
    if (!this.#session.isOpen) return { index: 0, refusal: refuse('not_allowed', 'This file is closed') }
    if (this.#session.isSigned)
      return {
        index: 0,
        refusal: refuse(
          'not_allowed',
          'This file is digitally signed, and a change ends the signature. Choose “Edit anyway” first',
        ),
      }
    if (this.#session.may === 'viewer')
      return { index: 0, refusal: refuse('not_allowed', 'You can look at this file, and not change it') }
    const changeId = this.#wire.calls.freshChangeId(),
      made = make(changeId)
    if ('refusal' in made) {
      if (otherwise === undefined || !this.#context.lacked) return made
      this.#session.steps.sent(changeId, scope)
      otherwise(changeId)
    } else {
      this.#session.steps.sent(changeId, scope)
      this.#session.catchUp.sent(made.turn)
      this.#session.send(made)
    }
    this.#changed()
    return changeId
  }
  #sayPlace(): void {
    if (this.#place === undefined || this.#place === this.#placeSent || this.#session.state !== 'connected') return
    this.#placeSent = this.#place
    this.#session.line.send({ kind: 'here', place: this.#place })
  }
  #tell(message: string): void {
    this.#notices = [...this.#notices, { id: `notice-${++this.#noticed}`, message }]
    this.#changed()
  }
  #changed(): void {
    const session = this.#session
    if (session.isOpen) {
      const warning = session.journal?.update(session, this.#greeted, this.#wire.calls.generation, () =>
        this.#changed(),
      )
      if (warning !== undefined)
        this.#notices = [...this.#notices, { id: `notice-${++this.#noticed}`, message: warning }]
    }
    if (!session.awaitingRevision || !session.line.isWelcome || session.catchUp.running) {
      this.#confirmation?.()
      this.#confirmation = undefined
    } else {
      this.#confirmation ??= session.life.after(revisionGrace, () => {
        this.#confirmation = undefined
        session.catchUp.begin(session.copy.waiting.map((change) => change.turn))
        session.catchUp.look()
        this.#changed()
      })
    }
    this.#view = this.#look()
    this.#sayAddress()
    for (const listener of this.#listeners) listener()
    this.#letFinish()
  }
  #look(): WorkView<Reader, K> {
    const { reader } = this.#session.copy,
      connected = this.#session.state === 'connected',
      isOpen = this.#session.isOpen,
      isLive = this.#session.ended === undefined,
      may = this.#session.may !== 'viewer' && isOpen && connected
    const snapshot: WorkView<Reader, K> = {
      id: this.#parts.id,
      kind: this.#parts.kind,
      reader,
      version: this.#session.copy.version,
      revision: this.#session.copy.revision,
      title: this.#session.title,
      role: this.#session.may,
      hasRole: this.#session.role,
      signed: this.#session.isSigned,
      uploaded: this.#parts.snapshot.uploaded,
      me: this.#session.people.find((p) => p.connection === this.#session.connection) ?? this.#parts.me,
      people: isOpen ? this.#session.people.filter((p) => p.connection !== this.#session.connection) : [],
      held: this.#session.holds.others,
      waiting: isLive
        ? (this.#session.journal?.count ?? 0) +
          (this.#session.journal?.writing ?? 0) +
          this.#session.copy.waiting.length +
          this.#session.work.waiting.length +
          Number(this.#session.awaitingRevision || this.#session.catchUp.running) +
          this.#session.steps.running +
          this.#sending
        : 0,
      unfinished: isLive ? this.#session.drafts.unfinished + this.#session.lost.length : 0,
      connected,
      line: connected && this.#session.catchUp.running ? 'connecting' : this.#session.state,
      ended: this.#session.ended ?? (isOpen ? undefined : 'checking'),
      isTooLarge: this.#session.isTooLarge,
      kept: isLive && !isOpen ? this.#session.allKept() : this.#session.kept,
      canUndo: may && this.#session.steps.canUndo,
      canRedo: may && this.#session.steps.canRedo,
      lost: [],
      toAsk: isOpen ? this.#session.lost : [],
      source: isOpen ? this.#source : undefined,
      notices:
        isOpen && !connected && this.#session.journal?.stored === true
          ? [...this.#notices, { id: 'recovery', message: 'Pending changes saved on this device' }]
          : this.#notices,
      goTo: this.#goTo,
      comments: isOpen ? reader.margin.comments : [],
      sources: isOpen ? reader.margin.sources : [],
      addressOf: (anchor) => (isOpen ? reader.addressOf(Schema.decodeUnknownSync(UserText)(anchor)) : undefined),
      revertRefresh: (at) => this.#revertRefresh(at, snapshot),
    }
    return snapshot
  }
}
