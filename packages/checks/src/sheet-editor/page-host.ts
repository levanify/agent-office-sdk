import { LocalCopy, OpenArtifact, Change, isRefusal, type ArtifactType, type Context, type FileHost, type FileView, type Lost, type PersonHere, type RawEdit, type StoredEdit } from '@office/core'
import { Lifetime } from '@office/draw/editor'

export interface Received { readonly edits: readonly RawEdit[]; readonly says: string }
const me: PersonHere = { id: 'u_me', name: 'Ada', colour: '#1f5eff', connection: 'me' }
export class PageHost<Reader, Writer extends Reader> implements FileHost<Reader> {
  readonly #lifetime = new Lifetime()
  #received: readonly Received[] = []
  #held: ReadonlyMap<string, PersonHere> = new Map()
  #delay = 60
  #connected = true
  #people: readonly PersonHere[] = []
  #lastHere = ''
  #role: FileView<Reader>['role'] = 'owner'
  readonly #type: ArtifactType<string, Reader, Writer>
  readonly #local: LocalCopy<Reader, Writer>
  readonly #server: OpenArtifact<Reader, Writer>
  readonly #listeners = new Set<() => void>()
  readonly #id: string
  #view: FileView<Reader>
  #revision = 0
  #count = 0
  #lost: readonly Lost[] = []
  #last: Change | undefined
  #unsent: readonly (() => void)[] = []
  #undo: readonly Change[] = []
  #redo: readonly Change[] = []
  #goTo: { readonly place: string; readonly turn: number } | undefined
  constructor(type: ArtifactType<string, Reader, Writer>, snapshot: Uint8Array, id: string) {
    this.#type = type
    this.#id = id
    this.#local = new LocalCopy(type, snapshot, 0)
    this.#server = new OpenArtifact(type, snapshot)
    this.#view = this.#made()
  }
  #made(): FileView<Reader> {
    return { id: this.#id, reader: this.#local.reader, version: this.#local.version, revision: this.#local.revision, title: 'Plan', role: this.#role, me, people: this.#people, held: this.#held, waiting: this.#local.waiting.length, connected: this.#connected, canUndo: this.#undo.length > 0, canRedo: this.#redo.length > 0, lost: this.#lost, notices: [], goTo: this.#goTo }
  }
  get received(): readonly Received[] { return this.#received }
  get lastHere(): string { return this.#lastHere }
  readonly answerAfter = (milliseconds: number): void => { this.#delay = milliseconds }
  readonly becomes = (role: FileView<Reader>['role']): void => { this.#role = role; this.changed() }
  readonly others = (people: readonly PersonHere[], held: readonly (readonly [string, PersonHere])[] = []): void => { this.#people = people; this.#held = new Map(held); this.changed() }
  readonly changed = (): void => { this.#view = this.#made(); for (const listener of this.#listeners) listener() }
  readonly #context = (author = 'u_me', authorName = 'Ada'): Context => ({ ids: { next: () => `${(++this.#count).toString(36)}${Math.random().toString(36).slice(2, 10)}` }, author, authorName, now: new Date().toISOString(), linked: () => undefined, upload: () => undefined })
  readonly subscribe = (listener: () => void): (() => void) => { this.#listeners.add(listener); return () => { this.#listeners.delete(listener) } }
  readonly view = (): FileView<Reader> => this.#view
  readonly server = (): Reader => this.#server.reader
  readonly saved = (): Uint8Array => this.#server.save()
  readonly canDo = (edit: string): boolean => this.#type.listed(edit) !== undefined
  readonly edit = (edits: readonly RawEdit[], says: string): ReturnType<FileHost<Reader>['edit']> => {
    const changeId = `c${++this.#count}`, left = { toServer: false }, made = this.#local.edit(edits, { ...this.#context(), leaveToServer: () => { left.toServer = true } }, changeId, says)
    if ('refusal' in made && !left.toServer) return made
    this.#received = [...this.#received, { edits, says }]
    this.changed()
    const send = (): void => { if ('refusal' in made) this.#throughServer(edits, changeId, says); else this.#serve(made.recorded.edits, changeId, says, made.turn) }
    if (this.#connected) this.#lifetime.after(this.#delay, send); else this.#unsent = [...this.#unsent, send]
    return undefined
  }
  #throughServer(edits: readonly RawEdit[], changeId: string, says: string): void {
    const done = this.#server.request(edits, this.#context(), { now: new Date().toISOString(), fresh: 'no' })
    if ('refusal' in done) throw new Error(done.refusal.message)
    const change = this.#change(done, changeId, says, 'u_me')
    this.#undo = [...this.#undo, change]
    this.#redo = []
    this.#lost = [...this.#lost, ...this.#local.take(change)]
    this.changed()
  }
  #change(recorded: Change['recorded'], changeId: string, says: string, by: string): Change {
    this.#revision++
    return Change.parse({ id: `h_${this.#revision}`, revision: this.#revision, changeId, by, byName: by === 'u_me' ? 'Ada' : 'Ben', via: 'web', session: 's_1', at: new Date().toISOString(), requestId: 'q_1', undoes: [], says, recorded })
  }
  #serve(edits: readonly StoredEdit[], changeId: string, says: string, turn: number | undefined, startsFrom?: readonly unknown[]): Change | undefined {
    const from = startsFrom === undefined ? 'person' : 'undo', done = this.#server.accept(edits, { now: new Date().toISOString(), fresh: 'no' }, {}, from, startsFrom)
    if ('refusal' in done) { if (turn !== undefined) this.#lost = [...this.#lost, ...this.#local.refused(turn, done.refusal)]; this.changed(); return undefined }
    const change = this.#change(done, changeId, says, 'u_me')
    if (from === 'person') { this.#undo = [...this.#undo, change]; this.#redo = [] }
    this.#lost = [...this.#lost, ...this.#local.take(change)]
    this.changed()
    return change
  }
  readonly #theirs = (recorded: Change['recorded'], says: string): Change => {
    const change = this.#change(recorded, `o${++this.#count}`, says, 'u_ben')
    this.#lost = [...this.#lost, ...this.#local.take(change)]
    this.changed()
    return change
  }
  readonly other = (edits: readonly RawEdit[]): void => {
    const done = this.#server.request(edits, this.#context('u_ben', 'Ben'), { now: new Date().toISOString(), fresh: 'no' })
    if ('refusal' in done) throw new Error(isRefusal(done.refusal) ? done.refusal.message : 'Refused')
    this.#last = this.#theirs(done, 'Someone else')
  }
  readonly otherUndoes = (): void => {
    if (this.#last === undefined) throw new Error('There is nothing to undo')
    const done = this.#server.accept(this.#last.recorded.undo, { now: new Date().toISOString(), fresh: 'no' }, {}, 'undo', [this.#last.recorded.resultsBefore])
    if ('refusal' in done) throw new Error(done.refusal.message)
    this.#theirs(done, 'Undo')
  }
  readonly online = (on: boolean): void => {
    this.#connected = on
    const unsent = on ? this.#unsent : []
    if (on) this.#unsent = []
    for (const send of unsent) send()
    this.changed()
  }
  readonly visit = (place: string): void => { this.#goTo = { place, turn: ++this.#count }; this.changed() }
  readonly undo = async (): Promise<void> => {
    const last = this.#undo.at(-1), made = last === undefined ? undefined : this.#serve(last.recorded.undo, `u${++this.#count}`, 'Undo', undefined, [last.recorded.resultsBefore])
    if (made !== undefined) { this.#undo = this.#undo.slice(0, -1); this.#redo = [...this.#redo, made] }
    this.changed()
    await Promise.resolve()
  }
  readonly redo = async (): Promise<void> => {
    const last = this.#redo.at(-1), made = last === undefined ? undefined : this.#serve(last.recorded.undo, `u${++this.#count}`, 'Redo', undefined, [last.recorded.resultsBefore])
    if (made !== undefined) { this.#redo = this.#redo.slice(0, -1); this.#undo = [...this.#undo, made] }
    this.changed()
    await Promise.resolve()
  }
  readonly hold = (place: string): Promise<PersonHere | undefined> => Promise.resolve(this.#held.get(place))
  readonly release = (): void => undefined
  readonly here = (place: string): void => { this.#lastHere = place }
  readonly ask = (): Promise<never> => Promise.reject(new Error('This page has no server'))
  readonly sendFile = (): Promise<never> => Promise.reject(new Error('This page has no server'))
  readonly openFile = (): void => undefined
  readonly forget = (id: string): void => { this.#lost = this.#lost.filter((l) => String(l.turn) !== id); this.changed() }
}
