import { Schema } from 'effect'
import {
  giving,
  Amount,
  ChangeId,
  FromBrowser,
  OpenArtifact,
  RequestId,
  Revision,
  UserText,
  placeFrom,
  refuse,
  type Change,
  type FromServer,
  type PersonHere,
  type Recorded,
  type Refusal,
  type Role,
  type Touch,
} from '@office/core'
import { Lifetime } from '@office/draw/editor'
import type { Answered, Asked, Door, Heard } from './door.ts'
import { Calls } from './calls.ts'
import { offline } from './failure.ts'
import { FileConnection, type FileParts } from './file-connection.ts'
import { page, settle, start, textOf, type Page, type Reader } from './small-page-cases.ts'
import { Wire } from './wire.ts'

const answer = (
  status: number,
  body: string | Uint8Array,
  headers: Readonly<Record<string, string>> = {},
): Answered => ({
  status,
  header: (name) => headers[name],
  text: () => Promise.resolve(typeof body === 'string' ? body : ''),
  bytes: () => Promise.resolve(typeof body === 'string' ? new Uint8Array() : body),
})
export const pause = (milliseconds: number): Promise<void> =>
  new Promise((go) => {
    new Lifetime().after(milliseconds, go)
  })
export async function until(done: () => boolean, what: string): Promise<void> {
  for (let i = 0; i < 1_500; i++) {
    if (done()) return
    await pause(10)
  }
  throw new Error(`This never happened: ${what}`)
}

const nameOf = (caller: Pick<Caller, 'connection'>): string => caller.connection ?? 's'
interface Caller {
  readonly id: string
  readonly name: string
  readonly heard: Heard
  readonly number: number
  readonly connection: string | undefined
}
export class SmallServer {
  #file = new OpenArtifact(page, start())
  #changes: readonly Change[] = []
  #keeps = 0
  #callers: readonly Caller[] = []
  #numbers = 0
  readonly #watchers = new Set<number>()
  #held = new Map<string, { readonly by: Caller; readonly turn: number }>()
  #up = true
  #busy = false
  #says: Answered | 'nothing' | undefined
  #down: 'away' | 'maintenance' | undefined
  #role: Role = 'editor'
  #signed = false
  readonly #wait: () => number
  readonly #loses: () => boolean
  #nowEvery: number | undefined
  constructor(wait: () => number = () => 1, loses: () => boolean = () => false) {
    this.#wait = wait
    this.#loses = loses
  }
  get text(): string {
    return textOf(this.#file.reader)
  }
  get changes(): readonly Change[] {
    return this.#changes
  }
  get up(): boolean {
    return this.#up
  }
  get lines(): number {
    return this.#callers.length
  }
  saysNowEvery(milliseconds: number): void {
    this.#nowEvery = milliseconds
  }
  sayNow(): void {
    for (const c of this.#callers) this.#say(c, { kind: 'now', revision: this.#changes.length })
  }
  sayUnknown(): void {
    for (const { heard } of this.#callers) heard.said(JSON.stringify({ kind: 'of a later server', revision: 99 }))
  }
  forgetOld(): void {
    this.#keeps = this.#changes.length
  }
  workWhileItLoads(): void {
    this.#busy = true
  }
  workElsewhere(value: number): void {
    const made = this.#file.request(
      [{ edit: 'append', value }],
      {
        ids: { next: () => `x${value}` },
        author: 'x',
        now: settle.now,
        linked: () => undefined,
        upload: () => undefined,
      },
      settle,
    )
    if (!('refusal' in made)) this.#save(made, `x${value}`, { id: 'x', name: 'x' })
  }
  writeElsewhere(key: string, value: number): void {
    const made = this.#file.request(
      [{ edit: 'write', key, value }],
      { ids: { next: () => 'x' }, author: 'x', now: settle.now, linked: () => undefined, upload: () => undefined },
      settle,
    )
    if (!('refusal' in made)) this.#save(made, `w${this.#changes.length}`, { id: 'x', name: 'x' })
  }
  get held(): readonly string[] {
    return [...this.#held.keys()]
  }
  cut(): void {
    const all = this.#callers
    this.#callers = []
    this.#held.clear()
    for (const c of all) c.heard.ended()
  }
  goAway(how: 'away' | 'maintenance'): void {
    this.#up = false
    this.#down = how
    this.cut()
  }
  answerOnly(says: 'nothing' | readonly [number, string] | undefined): void {
    this.#says =
      says === undefined || says === 'nothing'
        ? says
        : answer(says[0], JSON.stringify({ error: { refused: says[1], message: `It says ${says[1]}` } }))
  }
  comeBack(): void {
    this.#up = true
  }
  closeAll(why: 'no_access' | 'deleted' | 'maintenance' | 'moved' | 'restored'): void {
    for (const c of this.#callers) this.#say(c, { kind: 'closed', why })
  }
  become(role: Role): void {
    this.#role = role
  }
  filesChanged(workspace: string): void {
    for (const c of this.#callers)
      if (this.#watchers.has(c.number)) this.#say(c, { kind: 'files', workspaces: [workspace] })
  }
  hiccup(): void {
    for (const c of this.#callers) {
      const last = this.#changes.at(-1)
      if (last !== undefined) {
        this.#say(c, { kind: 'changed', change: last })
        this.#say(c, { kind: 'changed', change: last })
      }
    }
  }

  doorFor(id: string, name: string): Door {
    return {
      ask: async (asked) => {
        await pause(this.#wait())
        if (this.#says === 'nothing') throw offline()
        if (this.#says !== undefined) return this.#says
        if (!this.#up) {
          if (this.#down === 'away') throw offline()
          return answer(503, '{"refused":"maintenance","message":"Back soon"}')
        }
        const made = this.#answer(asked, id, name)
        await pause(this.#wait() * 3)
        return made
      },
      dial: (_path, heard) => {
        const number = ++this.#numbers
        let open = true
        this.#soon(() => {
          if (!open) return
          if (!this.#up) {
            heard.ended()
            return
          }
          this.#callers = [...this.#callers, { id, name, heard, number, connection: undefined }]
          heard.opened()
        })
        return {
          send: (text) => {
            this.#soon(() => {
              const caller = this.#callers.find((c) => c.number === number)
              if (open && caller !== undefined && !this.#loses())
                this.#hear(caller, Schema.decodeUnknownSync(FromBrowser)(JSON.parse(text)))
            }, number)
          },
          close: () => {
            open = false
            this.#leave(number)
          },
        }
      },
      whenBack: () => () => undefined,
    }
  }
  #order = new Map<number, Promise<void>>()
  #soon(go: () => void, line = 0): void {
    if (line === 0) {
      void pause(this.#wait()).then(go)
      return
    }
    this.#order.set(line, (this.#order.get(line) ?? Promise.resolve()).then(() => pause(this.#wait())).then(go))
  }
  #leave(number: number): void {
    this.#callers = this.#callers.filter((c) => c.number !== number)
    for (const [place, { by }] of this.#held) if (by.number === number) this.#held.delete(place)
    for (const c of this.#callers) this.#say(c, { kind: 'people', people: this.#people() })
  }
  #people(): readonly PersonHere[] {
    return this.#callers.map((c) => this.#person(c))
  }
  #person(c: Caller): PersonHere {
    return { id: c.id, name: c.name, colour: '#1f5eff', connection: nameOf(c) }
  }
  #say(caller: Caller, message: FromServer): void {
    const text = JSON.stringify(message)
    this.#soon(() => {
      if (!this.#loses() && this.#callers.some((c) => c.number === caller.number)) caller.heard.said(text)
    }, -caller.number)
  }
  #hear(caller: Caller, message: FromBrowser): void {
    switch (message.kind) {
      case 'watch':
        this.#watchers.add(caller.number)
        this.#say(caller, { kind: 'watching' })
        return
      case 'hello': {
        const me = { ...caller, connection: message.connection ?? `s:${caller.number}` }
        this.#callers = this.#callers.map((c) => (c.number === caller.number ? me : c))
        const at = message.revision ?? 0,
          missed = at < this.#keeps ? undefined : this.#changes.slice(at)
        this.#say(caller, {
          kind: 'welcome',
          connection: nameOf(me),
          revision: this.#changes.length,
          role: this.#role,
          title: 'Plan',
          generation: 'g1',
          people: this.#people(),
          ...(missed === undefined ? {} : { missed }),
          reload: missed === undefined,
          ...(this.#nowEvery === undefined ? {} : { nowEvery: this.#nowEvery }),
        })
        break
      }
      case 'change': {
        const before = this.#changes.find((c) => c.changeId === message.changeId)
        if (before !== undefined) {
          this.#say(caller, { kind: 'changed', change: before, yours: message.turn })
          return
        }
        const holder = [...this.#held].find(
          ([place, { by }]) =>
            by.number !== caller.number && message.edits.some((e) => JSON.stringify(e.recorded).includes(`"${place}"`)),
        )
        if (holder !== undefined) {
          this.#say(caller, {
            kind: 'refused',
            turn: message.turn,
            refused: 'locked',
            message: `${holder[1].by.name} is typing here`,
            by: holder[1].by.id,
          })
          return
        }
        const since = this.#changes.slice(message.baseRevision).filter((c) => c.session !== nameOf(caller))
        const made = this.#file.accept(message.edits, settle, {
          allow: (touches) =>
            since.some((c) => this.#file.clashes(touches, c.recorded.touched))
              ? refuse('changed_since', 'Someone changed this')
              : undefined,
        })
        if ('refusal' in made) {
          this.#say(caller, {
            kind: 'refused',
            turn: message.turn,
            refused: made.refusal.refused,
            message: made.refusal.message,
          })
          return
        }
        this.#save(made, message.changeId, caller, message.turn)
        break
      }
      case 'hold': {
        const there = this.#held.get(message.place)
        if (there !== undefined && there.by.number !== caller.number) {
          this.#say(caller, {
            kind: 'refused',
            turn: message.turn,
            refused: 'locked',
            message: `${there.by.name} is typing here`,
            by: there.by.id,
            place: message.place,
          })
          return
        }
        this.#held.set(message.place, { by: caller, turn: message.turn })
        this.#say(caller, { kind: 'held', turn: message.turn })
        for (const c of this.#callers) this.#say(c, { kind: 'holding', place: message.place, by: this.#person(caller) })
        break
      }
      case 'release':
        for (const [place, { by, turn }] of this.#held)
          if (by.number === caller.number && turn === message.turn) {
            this.#held.delete(place)
            for (const c of this.#callers) this.#say(c, { kind: 'holding', place })
          }
        break
      case 'here':
        break
    }
  }
  clash(touches: readonly Touch[], place: string): boolean {
    return this.#file.clashes(touches, [
      { uses: placeFrom(Schema.decodeUnknownSync(UserText)(place)), what: 'content' },
    ])
  }
  sign(): void {
    this.#signed = true
  }
  #save(
    recorded: Recorded,
    changeId: string,
    by: Pick<Caller, 'id' | 'name'> & { readonly number?: number; readonly connection?: string | undefined },
    turn?: number,
    undoes: readonly ChangeId[] = [],
  ): Change {
    const revision = this.#changes.length + 1
    this.#signed = false
    const saved: Change = {
      id: Schema.decodeUnknownSync(ChangeId)(`h_${revision}`),
      revision: Schema.decodeUnknownSync(Revision)(revision),
      changeId,
      by: by.id,
      byName: by.name,
      via: 'web',
      session: by.connection ?? 's',
      at: settle.now,
      requestId: Schema.decodeUnknownSync(RequestId)('q_1'),
      undoes,
      says: '',
      recorded,
    }
    this.#changes = [...this.#changes, saved]
    for (const c of this.#callers)
      this.#say(c, {
        kind: 'changed',
        change: saved,
        ...(c.number === by.number && turn !== undefined ? { yours: turn } : {}),
      })
    return saved
  }
  #bytes(): Uint8Array {
    const { values, total } = this.#file.reader
    return new TextEncoder().encode(
      JSON.stringify([[...values].filter(([key]) => this.#role !== 'viewer' || !key.startsWith('secret')), total]),
    )
  }
  #snapshot(): Answered {
    return answer(200, this.#bytes(), {
      'x-office-revision': String(this.#changes.length),
      'x-office-generation': 'g1',
      'x-office-title': 'Plan',
      'x-office-role': this.#role,
      ...(this.#signed ? { 'x-office-signed': 'yes' } : {}),
    })
  }
  #answer({ path, body, connection }: Asked, id: string, name: string): Answered {
    if (path.endsWith('/snapshot')) {
      const sent = this.#snapshot()
      if (this.#busy) {
        this.#busy = false
        this.workElsewhere(9_000)
      }
      return sent
    }
    const asked = Schema.decodeUnknownSync(
      giving({
        changeId: Schema.optional(Schema.String),
        of: Schema.optional(Schema.Array(Schema.String)),
        baseRevision: Schema.optional(Schema.Int),
        edits: Schema.optional(Schema.Array(giving({ edit: Schema.String }))),
      }),
    )(JSON.parse(typeof body === 'string' ? body : '{}'))
    const replied = { request: 'q_1', seen: 'q_1.1', generation: 'g1' }
    if (path === '/v1/fetch')
      return answer(
        200,
        JSON.stringify({ id: 'a_1', type: 'spreadsheet', what: 'outline', revision: this.#changes.length, ...replied }),
      )
    const changeId = asked.changeId ?? '',
      again = this.#changes.find((c) => c.changeId === changeId)
    if (again !== undefined)
      return answer(
        200,
        JSON.stringify({
          status: 'done',
          change: again.id,
          revision: again.revision,
          moved: 0,
          changes: [],
          alsoChanged: [],
          errors: [],
          ...replied,
        }),
      )
    const isHeld = (touches: readonly Touch[]): Refusal | undefined =>
      [...this.#held].some(
        ([place, { by }]) =>
          nameOf(this.#callers.find((c) => c.number === by.number) ?? by) !== connection && this.clash(touches, place),
      )
        ? refuse('locked', 'Somebody is typing here')
        : undefined
    if (path === '/v1/decide')
      return answer(
        200,
        JSON.stringify({
          status: 'done',
          change: this.#save(
            { edits: [], undo: [], touched: [], results: undefined, resultsBefore: undefined, moved: 0 },
            changeId,
            { id, name, connection },
          ).id,
          ...replied,
        }),
      )
    if (path === '/v1/edit') {
      const since = this.#changes.slice(asked.baseRevision)
      const made = this.#file.request(
        asked.edits ?? [],
        {
          ids: { next: () => 'x' },
          author: id,
          now: settle.now,
          upload: () => undefined,
          linked: () => ({
            artifact: Schema.decodeUnknownSync(Schema.declare((_any): _any is never => true))('a_2'),
            address: Schema.decodeUnknownSync(Schema.declare((_any): _any is never => true))('A1'),
            revision: 1,
            mark: 'm',
            format: undefined,
            rows: [[{ kind: 'number', number: Schema.decodeUnknownSync(Amount)(77) }]],
            shown: [['77']],
            old: false,
          }),
        },
        settle,
        {
          allow: (touches) =>
            isHeld(touches) ??
            (since.some((c) => this.#file.clashes(touches, c.recorded.touched))
              ? refuse('changed_since', 'Someone changed this')
              : undefined),
        },
      )
      if ('refusal' in made)
        return answer(409, JSON.stringify({ refused: made.refusal.refused, message: made.refusal.message }))
      const saved = this.#save(made, changeId, { id, name, connection })
      return answer(
        200,
        JSON.stringify({
          status: 'done',
          change: saved.id,
          revision: saved.revision,
          moved: 0,
          changes: [],
          alsoChanged: [],
          errors: [],
          ...replied,
        }),
      )
    }
    const target = this.#changes.find((c) => c.id === asked.of?.[0])
    if (target === undefined)
      return answer(404, JSON.stringify({ refused: 'not_allowed', message: 'There is nothing to undo' }))
    if (
      this.#changes
        .slice(target.revision)
        .some((c) => c.by !== id && this.#file.clashes(target.recorded.touched, c.recorded.touched))
    )
      return answer(200, JSON.stringify({ status: 'needs_review', reviewUrl: '/review/d_1', ...replied }))
    const made = this.#file.accept(target.recorded.undo, settle, { allow: isHeld }, 'undo')
    if ('refusal' in made)
      return answer(409, JSON.stringify({ refused: made.refusal.refused, message: made.refusal.message }))
    return answer(
      200,
      JSON.stringify({
        status: 'done',
        change: this.#save(made, changeId, { id, name, connection }, undefined, [target.id]).id,
        ...replied,
      }),
    )
  }
}

export type Open = FileConnection<Reader, Page>
export async function open(
  server: SmallServer,
  id: string,
  more: Partial<FileParts<Reader, Page>> = {},
  ticket: () => Promise<string> = () => Promise.resolve('t'),
): Promise<Open> {
  const door = server.doorFor(id, id),
    wire = new Wire(door, new Calls(door, new Lifetime(), () => undefined), ticket)
  const nothing = (): void => undefined
  return new FileConnection<Reader, Page>({
    type: page,
    wire,
    id: 'a_1',
    kind: 'spreadsheet',
    snapshot: await wire.snapshot('a_1'),
    me: { id, name: id, colour: '#000', connection: '' },
    openFile: nothing,
    serverDoes: undefined,
    toReview: nothing,
    toApprove: nothing,
    othersChanged: nothing,
    placed: nothing,
    titled: nothing,
    mayLess: nothing,
    endedFor: nothing,
    onlyReads: () => false,
    stopped: nothing,
    kept: [],
    ...more,
  })
}
export const ready = (file: Open): Promise<void> => until(() => file.view().connected, 'connected')
export const type = (file: Open, key: string, value: number): void => {
  file.edit([{ edit: 'write', key, value }], `Wrote ${value} in ${key}`)
}
export const shown = (file: Open, key: string): number | undefined => file.view().reader.values.get(key)
export const same = (server: SmallServer, ...files: readonly Open[]): Promise<void> =>
  until(
    () => files.every((f) => f.view().waiting === 0 && textOf(f.view().reader) === server.text),
    'everyone has the same file',
  )
