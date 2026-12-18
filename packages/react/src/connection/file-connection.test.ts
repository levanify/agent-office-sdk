import { describe, expect, it } from 'vitest'
import { z } from 'zod'
import { Amount, ChangeId, FromBrowser, OpenArtifact, RequestId, Revision, UserText, defineEdit, defineInverse, defineType, placeFrom, record, refuse, undoWith, type Change, type FromServer, type PersonHere, type Recorded, type Role } from '@office/core'
import { Lifetime } from '@office/draw/editor'
import { Margin, type HasMargin } from '@office/draw'
import { Calls } from './calls.ts'
import type { Answered, Asked, Door, Heard } from './door.ts'
import { offline } from './failure.ts'
import { FileConnection } from './file-connection.ts'
import { Wire } from './wire.ts'

interface Reader extends HasMargin { readonly values: ReadonlyMap<string, number>; readonly total: number }
class Page implements Reader {
  readonly margin = new Margin()
  readonly #values: Map<string, number>
  #total: number
  constructor(values: ReadonlyMap<string, number>, total: number) { this.#values = new Map(values); this.#total = total }
  get values(): ReadonlyMap<string, number> { return this.#values }
  get total(): number { return this.#total }
  readonly anchorFor = (address: string): UserText => UserText.parse(address)
  readonly addressOf = (anchor: UserText): string => anchor
  readonly put = (key: string, value: number | null): number | undefined => {
    const before = this.#values.get(key)
    if (value === null) this.#values.delete(key); else this.#values.set(key, value)
    return before
  }
  readonly putTotal = (total: number): number => { const before = this.#total; this.#total = total; return before }
}
const Put = record({ key: UserText, value: Amount.nullable() })
const put = defineInverse<Reader, Page>()({
  name: 'put', version: 1, stored: Put, refuses: [], check: () => undefined, touches: (_s, e) => [{ writes: placeFrom(e.key), what: 'content' }], apply: (state, e) => change(state, e.key, e.value),
})
function change(state: Page, key: UserText, value: number | null): ReturnType<typeof undoWith<Page, z.infer<typeof Put>>> {
  const before = state.put(key, value)
  return undoWith(put, { key, value: before === undefined ? null : Amount.parse(before) })
}
const write = defineEdit<Reader, Page>()({
  name: 'write', version: 1, role: 'editor', says: 'Writes a number', input: z.strictObject({ key: z.string(), value: z.number() }), stored: Put, refuses: [],
  resolve: (_s, i) => ({ key: UserText.parse(i.key), value: Amount.parse(i.value) }), check: () => undefined,
  touches: (_s, e) => [{ writes: placeFrom(e.key), what: 'content' }], apply: (state, e) => change(state, e.key, e.value), example: { key: 'a', value: 1 },
})
const append = defineEdit<Reader, Page>()({
  name: 'append', version: 1, role: 'editor', says: 'Adds a line', input: z.strictObject({ value: z.number() }), stored: Put, refuses: ['taken'],
  resolve: (_s, i, context) => ({ key: UserText.parse(context.ids.next()), value: Amount.parse(i.value) }),
  check: (state, e) => state.values.has(e.key) ? refuse('taken', 'This line is there already') : undefined,
  touches: (_s, e) => [{ writes: placeFrom(e.key), what: 'content' }], apply: (state, e) => change(state, e.key, e.value), example: { value: 1 },
})
const quote = defineEdit<Reader, Page>()({
  name: 'quote', version: 1, role: 'editor', says: 'Takes a number from another file', input: z.strictObject({ key: z.string(), from: z.string() }), stored: Put, refuses: ['gone'],
  resolve: (_s, i, context) => { const first = context.linked(i.from, 'A1')?.rows[0]?.[0]; return first?.kind === 'number' ? { key: UserText.parse(i.key), value: first.number } : refuse('gone', 'Nothing is there') },
  check: () => undefined, touches: (_s, e) => [{ writes: placeFrom(e.key), what: 'content' }], apply: (state, e) => change(state, e.key, e.value), example: { key: 'a', from: 'a_1' },
})
const page = defineType<Reader, Page>()({
  name: 'page', edits: [write, append, quote], inverses: [put], empty: () => new Uint8Array(),
  open: (bytes) => { const [values, total] = z.tuple([z.array(z.tuple([z.string(), z.number()])), z.number()]).parse(JSON.parse(new TextDecoder().decode(bytes))); return new Page(new Map(values), total) },
  save: (state) => new TextEncoder().encode(JSON.stringify([[...state.values].sort(([a], [b]) => a < b ? -1 : 1), state.total])),
  overlaps: (_s, a, b) => a === b,
  settle: (state) => { const after = [...state.values.values()].reduce((a, b) => a + b, 0); return { after, before: state.putTotal(after), count: 1 } },
  putResults: (state, results) => { state.putTotal(z.number().parse(results)) },
})
const start = new TextEncoder().encode(JSON.stringify([[['a', 1], ['b', 2]], 3]))
const textOf = (state: Reader): string => new TextDecoder().decode(page.save(state))
const settle = { now: '2026-12-19T00:00:00Z', fresh: 'no' } as const
const answer = (status: number, body: string | Uint8Array, headers: Readonly<Record<string, string>> = {}): Answered => ({
  status, header: (name) => headers[name], text: () => Promise.resolve(typeof body === 'string' ? body : ''), bytes: () => Promise.resolve(typeof body === 'string' ? new Uint8Array() : body),
})
const pause = (milliseconds: number): Promise<void> => new Promise((go) => { new Lifetime().after(milliseconds, go) })
async function until(done: () => boolean, what: string): Promise<void> {
  for (let i = 0; i < 1_500; i++) { if (done()) return; await pause(10) }
  throw new Error(`This never happened: ${what}`)
}

interface Caller { readonly id: string; readonly name: string; readonly heard: Heard; readonly number: number; readonly welcomed: boolean }
class SmallServer {
  #file = new OpenArtifact(page, start)
  #changes: readonly Change[] = []
  #keeps = 0
  #callers: readonly Caller[] = []
  #numbers = 0
  #held = new Map<string, { readonly by: Caller; readonly turn: number }>()
  #up = true
  #busy = false
  #down: 'away' | 'maintenance' | undefined
  #role: Role = 'editor'
  readonly #wait: () => number
  readonly #loses: () => boolean
  constructor(wait: () => number = () => 1, loses: () => boolean = () => false) { this.#wait = wait; this.#loses = loses }
  get text(): string { return textOf(this.#file.reader) }
  get changes(): readonly Change[] { return this.#changes }
  get lines(): number { return this.#callers.length }
  forgetOld(): void { this.#keeps = this.#changes.length }
  workWhileItLoads(): void { this.#busy = true }
  workElsewhere(value: number): void {
    const made = this.#file.request([{ edit: 'append', value }], { ids: { next: () => `x${value}` }, author: 'x', now: settle.now, linked: () => undefined, upload: () => undefined }, settle)
    if (!('refusal' in made)) this.#save(made, `x${value}`, { id: 'x', name: 'x' })
  }
  cut(): void { const all = this.#callers; this.#callers = []; this.#held.clear(); for (const c of all) c.heard.ended() }
  goAway(how: 'away' | 'maintenance'): void { this.#up = false; this.#down = how; this.cut() }
  comeBack(): void { this.#up = true }
  closeAll(why: 'no_access' | 'deleted' | 'maintenance' | 'moved' | 'restored'): void { for (const c of this.#callers) this.#say(c, { kind: 'closed', why }) }
  become(role: Role): void { this.#role = role }
  hiccup(): void { for (const c of this.#callers) { const last = this.#changes.at(-1); if (last !== undefined) { this.#say(c, { kind: 'changed', change: last }); this.#say(c, { kind: 'changed', change: last }) } } }

  doorFor(id: string, name: string): Door {
    return {
      ask: async (asked) => { await pause(this.#wait()); if (!this.#up) { if (this.#down === 'away') throw offline(); return answer(503, '{"refused":"maintenance","message":"Back soon"}') } const made = this.#answer(asked, id, name); await pause(this.#wait() * 3); return made },
      dial: (_path, heard) => {
        const number = ++this.#numbers
        let open = true
        this.#soon(() => { if (!open) return; if (!this.#up) { heard.ended(); return } this.#callers = [...this.#callers, { id, name, heard, number, welcomed: false }]; heard.opened() })
        return {
          send: (text) => { this.#soon(() => { const caller = this.#callers.find((c) => c.number === number); if (open && caller !== undefined && !this.#loses()) this.#hear(caller, FromBrowser.parse(JSON.parse(text))) }, number) },
          close: () => { open = false; this.#leave(number) },
        }
      },
      whenBack: () => () => undefined,
    }
  }
  #order = new Map<number, Promise<void>>()
  #soon(go: () => void, line = 0): void {
    if (line === 0) { void pause(this.#wait()).then(go); return }
    this.#order.set(line, (this.#order.get(line) ?? Promise.resolve()).then(() => pause(this.#wait())).then(go))
  }
  #leave(number: number): void {
    this.#callers = this.#callers.filter((c) => c.number !== number)
    for (const [place, { by }] of this.#held) if (by.number === number) this.#held.delete(place)
    for (const c of this.#callers) this.#say(c, { kind: 'people', people: this.#people() })
  }
  #people(): readonly PersonHere[] { return this.#callers.map((c) => this.#person(c)) }
  #person(c: Caller): PersonHere { return { id: c.id, name: c.name, colour: '#1f5eff', connection: String(c.number) } }
  #say(caller: Caller, message: FromServer): void { const text = JSON.stringify(message); this.#soon(() => { if (!this.#loses() && this.#callers.some((c) => c.number === caller.number)) caller.heard.said(text) }, -caller.number) }
  #hear(caller: Caller, message: FromBrowser): void {
    switch (message.kind) {
      case 'watch': return
      case 'hello': {
        const at = message.revision ?? 0, missed = at < this.#keeps ? undefined : this.#changes.slice(at)
        this.#say(caller, { kind: 'welcome', connection: String(caller.number), revision: this.#changes.length, role: this.#role, title: 'Plan', generation: 'g1', people: this.#people(), ...(missed === undefined ? {} : { missed }), reload: missed === undefined })
        break
      }
      case 'change': {
        const before = this.#changes.find((c) => c.changeId === message.changeId)
        if (before !== undefined) { this.#say(caller, { kind: 'changed', change: before, yours: message.turn }); return }
        const holder = [...this.#held].find(([place, { by }]) => by.number !== caller.number && message.edits.some((e) => JSON.stringify(e.recorded).includes(`"${place}"`)))
        if (holder !== undefined) { this.#say(caller, { kind: 'refused', turn: message.turn, refused: 'locked', message: `${holder[1].by.name} is typing here`, by: holder[1].by.id }); return }
        const since = this.#changes.slice(message.baseRevision).filter((c) => c.by !== caller.id)
        const made = this.#file.accept(message.edits, settle, { allow: (touches) => since.some((c) => this.#file.clashes(touches, c.recorded.touched)) ? refuse('changed_since', 'Someone changed this') : undefined })
        if ('refusal' in made) { this.#say(caller, { kind: 'refused', turn: message.turn, refused: made.refusal.refused, message: made.refusal.message }); return }
        this.#save(made, message.changeId, caller, message.turn)
        break
      }
      case 'hold': {
        const there = this.#held.get(message.place)
        if (there !== undefined && there.by.number !== caller.number) { this.#say(caller, { kind: 'refused', turn: message.turn, refused: 'locked', message: `${there.by.name} is typing here`, by: there.by.id, place: message.place }); return }
        this.#held.set(message.place, { by: caller, turn: message.turn })
        this.#say(caller, { kind: 'held', turn: message.turn })
        for (const c of this.#callers) this.#say(c, { kind: 'holding', place: message.place, by: this.#person(caller) })
        break
      }
      case 'release': for (const [place, { by, turn }] of this.#held) if (by.number === caller.number && turn === message.turn) { this.#held.delete(place); for (const c of this.#callers) this.#say(c, { kind: 'holding', place }) } break
      case 'here': break
    }
  }
  #save(recorded: Recorded, changeId: string, by: Pick<Caller, 'id' | 'name'> & { readonly number?: number }, turn?: number, undoes: readonly ChangeId[] = []): Change {
    const revision = this.#changes.length + 1
    const saved: Change = { id: ChangeId.parse(`h_${revision}`), revision: Revision.parse(revision), changeId, by: by.id, byName: by.name, via: 'web', session: 's', at: settle.now, requestId: RequestId.parse('q_1'), undoes, says: '', recorded }
    this.#changes = [...this.#changes, saved]
    for (const c of this.#callers) this.#say(c, { kind: 'changed', change: saved, ...(c.number === by.number && turn !== undefined ? { yours: turn } : {}) })
    return saved
  }
  #snapshot(): Answered { return answer(200, this.#file.save(), { 'x-office-revision': String(this.#changes.length), 'x-office-generation': 'g1', 'x-office-title': 'Plan', 'x-office-role': this.#role }) }
  #answer({ path, body }: Asked, id: string, name: string): Answered {
    if (path.endsWith('/snapshot')) {
      const sent = this.#snapshot()
      if (this.#busy) { this.#busy = false; this.workElsewhere(9_000) }
      return sent
    }
    const asked = z.looseObject({ changeId: z.string().optional(), of: z.array(z.string()).optional(), edits: z.array(z.looseObject({ edit: z.string() })).optional() }).parse(JSON.parse(typeof body === 'string' ? body : '{}'))
    const replied = { request: 'q_1', seen: 'q_1.1', generation: 'g1' }
    if (path === '/v1/fetch') return answer(200, JSON.stringify({ id: 'a_1', type: 'spreadsheet', what: 'outline', revision: this.#changes.length, ...replied }))
    const changeId = asked.changeId ?? '', again = this.#changes.find((c) => c.changeId === changeId)
    if (again !== undefined) return answer(200, JSON.stringify({ status: 'done', change: again.id, revision: again.revision, moved: 0, changes: [], alsoChanged: [], errors: [], ...replied }))
    if (path === '/v1/edit') {
      const made = this.#file.request(asked.edits ?? [], { ids: { next: () => 'x' }, author: id, now: settle.now, upload: () => undefined, linked: () => ({ artifact: z.custom<never>(() => true).parse('a_2'), address: z.custom<never>(() => true).parse('A1'), revision: 1, mark: 'm', format: undefined, rows: [[{ kind: 'number', number: Amount.parse(77) }]], shown: [['77']], old: false }) }, settle)
      if ('refusal' in made) return answer(409, JSON.stringify({ refused: made.refusal.refused, message: made.refusal.message }))
      const saved = this.#save(made, changeId, { id, name })
      return answer(200, JSON.stringify({ status: 'done', change: saved.id, revision: saved.revision, moved: 0, changes: [], alsoChanged: [], errors: [], ...replied }))
    }
    const target = this.#changes.find((c) => c.id === asked.of?.[0])
    if (target === undefined) return answer(404, JSON.stringify({ refused: 'not_allowed', message: 'There is nothing to undo' }))
    if (this.#changes.slice(target.revision).some((c) => c.by !== id && this.#file.clashes(target.recorded.touched, c.recorded.touched))) return answer(200, JSON.stringify({ status: 'needs_review', reviewUrl: '/review/d_1', ...replied }))
    const made = this.#file.accept(target.recorded.undo, settle, {}, 'undo')
    if ('refusal' in made) return answer(409, JSON.stringify({ refused: made.refusal.refused, message: made.refusal.message }))
    return answer(200, JSON.stringify({ status: 'done', change: this.#save(made, changeId, { id, name }, undefined, [target.id]).id, ...replied }))
  }
}
type Open = FileConnection<Reader, Page>
async function open(server: SmallServer, id: string, name = id, toReview: (address: string) => void = () => undefined): Promise<Open> {
  const door = server.doorFor(id, name), wire = new Wire(door, new Calls(door, new Lifetime(), () => undefined), () => Promise.resolve('t'))
  return new FileConnection({ type: page, wire, id: 'a_1', kind: 'spreadsheet', snapshot: await wire.snapshot('a_1'), me: { id, name, colour: '#000', connection: '' }, openFile: () => undefined, serverDoes: undefined, toReview, toApprove: () => undefined, othersChanged: () => undefined, placed: () => undefined, titled: () => undefined })
}
const ready = (file: Open): Promise<void> => until(() => file.view().connected, 'connected')
const type = (file: Open, key: string, value: number): void => { file.edit([{ edit: 'write', key, value }], `Wrote ${value} in ${key}`) }
const shown = (file: Open, key: string): number | undefined => file.view().reader.values.get(key)
const same = (server: SmallServer, ...files: readonly Open[]): Promise<void> => until(() => files.every((f) => f.view().waiting === 0 && textOf(f.view().reader) === server.text), 'everyone has the same file')

describe('a file in the browser', () => {
  it('E01 shows everyone the same file, through lost lines, repeated messages and forgotten history', async () => {
    let seed = 11
    const random = (below: number): number => { seed = (seed * 1_103_515_245 + 12_345) % 2_147_483_648; return (seed >> 8) % below }
    const play = async (): Promise<string | undefined> => {
      const server = new SmallServer(() => random(12)), files = await Promise.all(['ana', 'ben', 'cleo'].map((id) => open(server, id)))
      const made: string[] = []
      let n = 100
      for (let step = 0; step < 40; step++) {
        const file = files[random(files.length)], what = random(20)
        if (file === undefined) continue
        if (what < 8) type(file, ['a', 'b', 'c'][random(3)] ?? 'a', ++n)
        else if (what < 13) { file.edit([{ edit: 'append', value: ++n }], `Line ${n}`); made.push(String(n)) }
        else if (what === 13) server.cut()
        else if (what === 14) server.forgetOld()
        else if (what === 15) { server.forgetOld(); server.cut() }
        else if (what === 16) server.hiccup()
        await pause(random(15))
      }
      await same(server, ...files)
      const values = [...files[0]?.view().reader.values.values() ?? []].map(String), lost = files.flatMap((f) => f.view().toAsk).map((l) => l.says)
      const wrong = made.filter((value) => values.filter((v) => v === value).length + lost.filter((says) => says === `Line ${value}`).length !== 1)
      const ids = server.changes.map((c) => c.changeId)
      for (const f of files) f.close()
      return wrong.length > 0 || new Set(ids).size !== ids.length ? `${wrong.join()} of ${made.length}` : undefined
    }
    const results = await Promise.all(Array.from({ length: 60 }, play))
    expect(results.filter((r) => r !== undefined)).toEqual([])
  })
  it('E02 shows the last thing typed, undoes step by step and redoes', async () => {
    const server = new SmallServer(() => 15), file = await open(server, 'ana')
    await ready(file)
    type(file, 'a', 7)
    type(file, 'a', 9)
    expect(shown(file, 'a')).toBe(9)
    expect(file.view().waiting).toBe(2)
    const twice = [file.undo(), file.undo()]
    await Promise.all(twice)
    await until(() => shown(file, 'a') === 1, 'both undone')
    expect(file.view().canUndo).toBe(false)
    await file.redo()
    await until(() => shown(file, 'a') === 7, 'one redone')
    await file.redo()
    await until(() => shown(file, 'a') === 9, 'both redone')
    await file.undo()
    await until(() => shown(file, 'a') === 7, 'undone again')
    type(file, 'b', 5)
    expect(file.view().canRedo).toBe(false)
    await same(server, file)
    expect(shown(file, 'b')).toBe(5)
    file.close()
  })
  it('E05 keeps what was typed without a line, sends it once, and gives back what was refused', async () => {
    const server = new SmallServer(), ana = await open(server, 'ana'), ben = await open(server, 'ben')
    await Promise.all([ready(ana), ready(ben)])
    server.goAway('away')
    type(ana, 'a', 50)
    ana.edit([{ edit: 'append', value: 51 }], 'Added 51')
    expect(shown(ana, 'a')).toBe(50)
    expect(ana.view().connected).toBe(false)
    expect(ana.view().line).toBe('offline')
    expect(ana.view().waiting).toBe(2)
    server.comeBack()
    await ready(ben)
    await ready(ana)
    await same(server, ana, ben)
    expect(server.changes.length).toBe(2)
    await ana.hold('b')
    await until(() => ben.view().held.get('b')?.name === 'ana', 'Ben sees who is typing')
    type(ben, 'b', 60)
    await until(() => ben.view().toAsk.length === 1, 'the edit came back')
    expect(shown(ben, 'b')).toBe(2)
    expect(ben.view().toAsk[0]?.says).toBe('Wrote 60 in b')
    expect(ben.view().lost, 'the editor does not ask as well').toEqual([])
    const [lost] = ben.view().toAsk
    ana.release()
    await until(() => ben.view().held.size === 0, 'Ben may type')
    expect(lost === undefined ? undefined : ben.typeAgain(lost)).toBe(undefined)
    expect(ben.view().toAsk).toEqual([])
    await same(server, ana, ben)
    expect(shown(ana, 'b')).toBe(60)
    ana.close()
    ben.close()
  })
  it('E04 says who holds a place, and asks for it again after the line was lost', async () => {
    const server = new SmallServer(), ana = await open(server, 'ana'), ben = await open(server, 'ben')
    await Promise.all([ready(ana), ready(ben)])
    expect(await ana.hold('a')).toBe(undefined)
    expect((await ben.hold('a'))?.name).toBe('ana')
    server.cut()
    await ready(ben)
    await ready(ana)
    await until(() => ben.view().held.get('a')?.name === 'ana', 'the place is held again')
    ana.close()
    await until(() => ben.view().people.length === 0, 'Ana has gone')
    expect(await ben.hold('a')).toBe(undefined)
    ben.close()
  })
  it('E15 keeps the typed text when the file moves to another server or comes back from a backup', async () => {
    const server = new SmallServer(() => 5), file = await open(server, 'ana')
    await ready(file)
    for (const why of ['moved', 'restored', 'maintenance'] as const) {
      type(file, 'a', server.changes.length + 200)
      server.closeAll(why)
      type(file, 'b', server.changes.length + 300)
      if (why === 'maintenance') await until(() => file.view().line === 'maintenance', 'it says why')
      await until(() => file.view().connected && file.view().waiting === 0, 'saved after all')
    }
    await same(server, file)
    expect(server.changes.length).toBe(6)
    expect(file.view().toAsk).toEqual([])
    file.close()
  })
  it('E01 misses nothing that happens while the file is loaded again', async () => {
    const server = new SmallServer(() => 10), file = await open(server, 'ana')
    await ready(file)
    server.cut()
    server.workElsewhere(8_000)
    server.forgetOld()
    server.workWhileItLoads()
    type(file, 'b', 32)
    await until(() => shown(file, 'x9000') === 9_000, 'the late work is here')
    expect(shown(file, 'x8000')).toBe(8_000)
    await same(server, file)
    file.close()
  })
  it('E01 notices a line that says nothing any more', async () => {
    let deaf = false
    const server = new SmallServer(() => 1, () => deaf), file = await open(server, 'ana')
    await ready(file)
    deaf = true
    type(file, 'a', 5)
    await until(() => !file.view().connected, 'the line is given up')
    expect(shown(file, 'a')).toBe(5)
    deaf = false
    await same(server, file)
    expect(server.changes.length).toBe(1)
    file.close()
  })
  it('P03 ends at once when access ends, and P05 a viewer changes nothing', async () => {
    const server = new SmallServer(), file = await open(server, 'ana')
    await ready(file)
    server.closeAll('no_access')
    await until(() => file.view().ended === 'no_access', 'it has ended')
    expect(file.edit([{ edit: 'write', key: 'a', value: 1 }], '')?.refusal.refused).toBe('not_allowed')
    await until(() => server.lines === 0, 'nothing is left open')
    const looking = new SmallServer()
    looking.become('viewer')
    const viewer = await open(looking, 'vic')
    await ready(viewer)
    expect(viewer.edit([{ edit: 'write', key: 'a', value: 5 }], '')?.refusal.refused).toBe('not_allowed')
    expect(shown(viewer, 'a')).toBe(1)
    viewer.close()
  })
  it('E08 does not undo over the work of someone else', async () => {
    const led: string[] = [], server = new SmallServer(), ana = await open(server, 'ana', 'ana', (address) => { led.push(address) }), ben = await open(server, 'ben')
    await Promise.all([ready(ana), ready(ben)])
    type(ana, 'a', 5)
    await same(server, ana, ben)
    type(ben, 'a', 6)
    await same(server, ana, ben)
    await ana.undo()
    expect(shown(ana, 'a')).toBe(6)
    expect(led.length).toBe(1)
    expect(ana.view().canRedo).toBe(false)
    ana.close()
    ben.close()
  })
  it('L01 lets the server do an edit that needs another file', async () => {
    const server = new SmallServer(), file = await open(server, 'ana')
    await ready(file)
    expect(file.edit([{ edit: 'quote', key: 'q', from: 'a_2' }], 'Linked a number')).toBe(undefined)
    await until(() => shown(file, 'q') === 77, 'the number arrived')
    await until(() => file.view().canUndo, 'it is a step of this person')
    await file.undo()
    await until(() => shown(file, 'q') === undefined, 'and can be undone')
    file.close()
  })
  it('R06 leaves nothing behind after 40 files', async () => {
    const server = new SmallServer()
    for (let i = 0; i < 40; i++) {
      const file = await open(server, 'ana')
      if (i % 2 === 0) await ready(file)
      if (i % 3 === 0) type(file, 'a', i)
      file.close()
      await file.settled()
    }
    await pause(400)
    expect(server.lines).toBe(0)
  })
})
