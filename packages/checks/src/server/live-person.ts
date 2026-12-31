import { randomUUID } from 'node:crypto'
import { on, once } from 'node:events'
import { FromServer, StoredEdit, type FromBrowser } from '@office/core'
import type { Office } from '@office/server'
import { Schema } from 'effect'
import type { Caller } from './test-office.ts'

export interface Line {
  readonly send: (text: string) => void
  readonly leave: () => void
}
type Kind = FromServer['kind']
type Of<K extends Kind> = Extract<FromServer, { readonly kind: K }>
type Picks = { readonly [K in Kind]: (message: FromServer) => Of<K> | undefined }
const picks: Picks = {
  welcome: (m) => (m.kind === 'welcome' ? m : undefined),
  changed: (m) => (m.kind === 'changed' ? m : undefined),
  refused: (m) => (m.kind === 'refused' ? m : undefined),
  held: (m) => (m.kind === 'held' ? m : undefined),
  holding: (m) => (m.kind === 'holding' ? m : undefined),
  people: (m) => (m.kind === 'people' ? m : undefined),
  now: (m) => (m.kind === 'now' ? m : undefined),
  watching: (m) => (m.kind === 'watching' ? m : undefined),
  files: (m) => (m.kind === 'files' ? m : undefined),
  closed: (m) => (m.kind === 'closed' ? m : undefined),
}
export class LivePerson {
  readonly #heard: FromServer[] = []
  readonly #line: Line
  #waiting: readonly ((message: FromServer) => boolean)[] = []
  #read = 0
  #atNext: readonly (() => void)[] = []
  constructor(open: (hear: (text: string) => void) => Line) {
    this.#line = open((text) => {
      this.#hear(Schema.decodeUnknownSync(FromServer)(JSON.parse(text)))
    })
  }
  get heard(): readonly FromServer[] {
    return this.#heard
  }
  say(message: FromBrowser): void {
    this.#line.send(JSON.stringify(message))
  }
  leave(): void {
    this.#line.leave()
  }
  async next<K extends Kind>(kind: K): Promise<Of<K>> {
    const pick = picks[kind]
    while (this.#read < this.#heard.length) {
      const message = this.#heard[this.#read++],
        found = message === undefined ? undefined : pick(message)
      if (found !== undefined) return found
    }
    return new Promise((resolve) => {
      this.#waiting = [
        ...this.#waiting,
        (message) => {
          const found = pick(message)
          if (found !== undefined) resolve(found)
          return found !== undefined
        },
      ]
    })
  }
  async untilHeard<T>(find: (heard: readonly FromServer[]) => T | undefined): Promise<T> {
    for (;;) {
      const found = find(this.#heard)
      if (found !== undefined) return found
      await new Promise<void>((go) => {
        this.#atNext = [...this.#atNext, go]
      })
    }
  }
  #hear(message: FromServer): void {
    this.#heard.push(message)
    const waiting = this.#atNext
    this.#atNext = []
    for (const go of waiting) go()
    const first = this.#waiting.find((isFor) => isFor(message))
    if (first === undefined) return
    this.#waiting = this.#waiting.filter((w) => w !== first)
    this.#read = this.#heard.length
  }
}
export function overTheWire(address: string, hear: (text: string) => void): Line {
  const socket = new WebSocket(address),
    open = once(socket, 'open')
  const listen = async (): Promise<void> => {
    for await (const [event] of on(socket, 'message', { close: ['close'] }))
      hear(Schema.decodeUnknownSync(Schema.Struct({ data: Schema.String }))(event).data)
  }
  void listen()
  return {
    send: (text) => {
      void open.then(() => {
        socket.send(text)
      })
    },
    leave: () => {
      socket.close()
    },
  }
}
export function goesLive(
  office: Office,
  who: Caller,
  artifact: string,
  revision?: number,
  draft?: string,
  connection?: string,
): LivePerson {
  const person = new LivePerson((hear) => {
    const connection = office.rooms.connect({ send: hear, close: () => undefined })
    return {
      send: (text) => {
        connection.said(text)
      },
      leave: () => {
        connection.end()
      },
    }
  })
  void office.rooms.tickets.keep(who.key).then((ticket) => {
    person.say({
      kind: 'hello',
      id: artifact,
      ticket,
      ...(revision === undefined ? {} : { revision }),
      ...(draft === undefined ? {} : { draft }),
      ...(connection === undefined ? {} : { connection }),
    })
  })
  return person
}
export async function watches(office: Office, who: Caller): Promise<LivePerson> {
  const person = new LivePerson((hear) => {
    const connection = office.rooms.connect({ send: hear, close: () => undefined })
    return {
      send: (text) => {
        connection.said(text)
      },
      leave: () => {
        connection.end()
      },
    }
  })
  person.say({ kind: 'watch', ticket: await office.rooms.tickets.keep(who.key) })
  await person.next('watching')
  return person
}
const stored = (edit: string, recorded: unknown): StoredEdit =>
  Schema.decodeUnknownSync(StoredEdit)({ edit, version: 1, recorded })
export const puts = (line: string, text: string): StoredEdit =>
  stored('setLine', { id: line, content: { kind: 'text', text } })
export const remarks = (line: string, text: string, by: string): StoredEdit =>
  stored('remark', {
    remark: { id: `r_${randomUUID().replaceAll('-', '')}`, line, text, secret: false, by, from: null },
  })
export const links = (
  line: string,
  source: string,
  said: { readonly number?: number; readonly total?: number } = {},
): StoredEdit =>
  stored('setLine', {
    id: line,
    content: {
      kind: 'linked',
      number: said.number ?? 1,
      source: { artifact: source, address: 'total', place: 'total', at: 1, mark: `total|${said.total ?? 1}` },
    },
  })
export const changing = (
  turn: number,
  base: number,
  edits: readonly StoredEdit[],
  changeId = `g1-${randomUUID()}`,
): FromBrowser => ({ kind: 'change', turn, baseRevision: base, changeId, edits })
