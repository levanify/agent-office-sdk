import { Schema } from 'effect'
import {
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
  type RawEdit,
  type Recorded,
  type Refusal,
  type Role,
  type Touch,
} from '@office/core'
import './content-replies.ts'
import type { Answered, Asked, Door } from './door.ts'
import { offline } from './failure.ts'
import { fromPromise } from './page-runner.ts'
import {
  AskedAction,
  Roads,
  answer,
  asSomebody,
  edited,
  linkedCell,
  nameOf,
  nothingRecorded,
  pause,
  refuses,
  replies,
  type Caller,
} from './small-answer-cases.ts'
import { page, settle, start, textOf } from './small-page-cases.ts'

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
  readonly #roads: Roads
  readonly #loses: () => boolean
  #nowEvery: number | undefined
  constructor(wait: () => number = () => 1, loses: () => boolean = () => false) {
    this.#wait = wait
    this.#roads = new Roads(wait)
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
    this.#elsewhere([{ edit: 'append', value }], `x${value}`, `x${value}`)
  }
  writeElsewhere(key: string, value: number): void {
    this.#elsewhere([{ edit: 'write', key, value }], 'x', `w${this.#changes.length}`)
  }
  #elsewhere(edits: readonly RawEdit[], id: string, changeId: string): void {
    const made = this.#file.request(edits, asSomebody(id), settle)
    if (!('refusal' in made)) this.#save(made, changeId, { id: 'x', name: 'x' })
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
      ask: (asked) =>
        fromPromise(async () => {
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
        }),
      dial: (_path, heard) => {
        const number = ++this.#numbers
        let open = true
        this.#roads.soon(() => {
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
            this.#roads.soon(() => {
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
    this.#roads.soon(() => {
      if (!this.#loses() && this.#callers.some((c) => c.number === caller.number)) caller.heard.said(text)
    }, -caller.number)
  }
  #hasChanged(since: readonly Change[], touches: readonly Touch[]): Refusal | undefined {
    return since.some((c) => this.#file.clashes(touches, c.recorded.touched))
      ? refuse('changed_since', 'Someone changed this')
      : undefined
  }
  #isTyping(caller: Caller, turn: number, by: Caller, place?: string): void {
    const says = { refused: 'locked', message: `${by.name} is typing here`, by: by.id }
    this.#say(caller, { kind: 'refused', turn, ...says, ...(place === undefined ? {} : { place }) })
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
          this.#isTyping(caller, message.turn, holder[1].by)
          return
        }
        const since = this.#changes.slice(message.baseRevision).filter((c) => c.session !== nameOf(caller))
        const made = this.#file.accept(message.edits, settle, {
          allow: (touches) => this.#hasChanged(since, touches),
        })
        if ('refusal' in made) {
          const { refused, message: says } = made.refusal
          this.#say(caller, { kind: 'refused', turn: message.turn, refused, message: says })
          return
        }
        this.#save(made, message.changeId, caller, message.turn)
        break
      }
      case 'hold': {
        const there = this.#held.get(message.place)
        if (there !== undefined && there.by.number !== caller.number) {
          this.#isTyping(caller, message.turn, there.by, message.place)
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
    const asked = Schema.decodeUnknownSync(AskedAction)(JSON.parse(typeof body === 'string' ? body : '{}'))
    if (path === '/v1/fetch')
      return replies({ id: 'a_1', type: 'spreadsheet', what: 'outline', revision: this.#changes.length })
    const changeId = asked.changeId ?? '',
      again = this.#changes.find((c) => c.changeId === changeId)
    if (again !== undefined) return edited(again)
    const isHeld = (touches: readonly Touch[]): Refusal | undefined =>
      [...this.#held].some(
        ([place, { by }]) =>
          nameOf(this.#callers.find((c) => c.number === by.number) ?? by) !== connection && this.clash(touches, place),
      )
        ? refuse('locked', 'Somebody is typing here')
        : undefined
    if (path === '/v1/decide')
      return replies({
        status: 'done',
        change: this.#save(nothingRecorded(), changeId, { id, name, connection }).id,
      })
    if (path === '/v1/edit') {
      const since = this.#changes.slice(asked.baseRevision)
      const made = this.#file.request(
        asked.edits ?? [],
        { ...asSomebody('x'), author: id, linked: linkedCell },
        settle,
        {
          allow: (touches) => isHeld(touches) ?? this.#hasChanged(since, touches),
        },
      )
      if ('refusal' in made) return refuses(made.refusal)
      return edited(this.#save(made, changeId, { id, name, connection }))
    }
    const target = this.#changes.find((c) => c.id === asked.of?.[0])
    if (target === undefined)
      return answer(404, JSON.stringify({ refused: 'not_allowed', message: 'There is nothing to undo' }))
    if (
      this.#changes
        .slice(target.revision)
        .some((c) => c.by !== id && this.#file.clashes(target.recorded.touched, c.recorded.touched))
    )
      return replies({ status: 'needs_review', reviewUrl: '/review/d_1' })
    const made = this.#file.accept(target.recorded.undo, settle, { allow: isHeld }, 'undo')
    if ('refusal' in made) return refuses(made.refusal)
    return replies({
      status: 'done',
      change: this.#save(made, changeId, { id, name, connection }, undefined, [target.id]).id,
    })
  }
}
