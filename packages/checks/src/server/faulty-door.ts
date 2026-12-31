import { scheduler } from 'node:timers/promises'
import { Effect } from 'effect'
import { connectionHeader } from '@office/core'
import type { Office } from '@office/server'
import type { Answered, Asked, Door, Heard, Line } from '../../../react/src/connection/door.ts'
import { failureFrom, offline } from '../../../react/src/connection/failure.ts'
import { seeded } from './breaking-wire.ts'
import { headersOf } from './test-office.ts'

export interface Faults {
  readonly lost: number
  readonly doubled: number
  readonly cut: number
  readonly delay: number
}
export type Fault = 'lost' | 'doubled' | 'cut'
export type Way = 'up' | 'down'
export type Planned = (way: Way) => Fault | undefined
export const noFaults: Faults = { lost: 0, doubled: 0, cut: 0, delay: 2 }
export const pause = (milliseconds: number): Promise<void> => scheduler.wait(milliseconds)
const clock = '{"kind":"now"'
const sentChange = /"kind":"change".*?"changeId":"([^"]+)"/,
  askedChange = /"changeId":"([^"]+)"/
class FaultyLine {
  readonly #heard: Heard
  readonly #rolls: () => number
  readonly #faults: () => Faults
  readonly #planned: Planned
  readonly #ended: (line: FaultyLine) => void
  readonly #to: ReturnType<Office['rooms']['connect']>
  readonly #order = { up: Promise.resolve(), down: Promise.resolve() }
  #isOpen = true
  constructor(
    office: Office,
    heard: Heard,
    rolls: () => number,
    faults: () => Faults,
    planned: Planned,
    ended: (line: FaultyLine) => void,
  ) {
    this.#heard = heard
    this.#rolls = rolls
    this.#faults = faults
    this.#planned = planned
    this.#ended = ended
    this.#to = office.rooms.connect({
      send: (text) => {
        if (text.startsWith(clock))
          this.#follows('down', () => {
            heard.said(text)
          })
        else
          this.#carry('down', () => {
            heard.said(text)
          })
      },
      close: () => {
        this.#later('down', () => {
          this.cut()
        })
      },
    })
    this.#later('down', heard.opened)
  }
  readonly send = (text: string): void => {
    this.#carry('up', () => {
      this.#to.said(text)
    })
  }
  readonly cut = (): void => {
    if (!this.#isOpen) return
    this.close()
    this.#heard.ended()
  }
  readonly close = (): void => {
    if (!this.#isOpen) return
    this.#isOpen = false
    this.#to.end()
    this.#ended(this)
  }
  #later(way: Way, go: () => void): void {
    const wait = this.#rolls() * this.#faults().delay
    this.#order[way] = this.#order[way].then(() => pause(wait))
    this.#follows(way, go)
  }
  #follows(way: Way, go: () => void): void {
    this.#order[way] = this.#order[way].then(() => {
      if (this.#isOpen) go()
    })
  }
  #carry(way: Way, go: () => void): void {
    const { lost, doubled, cut } = this.#faults(),
      roll = this.#rolls(),
      planned = this.#planned(way)
    if (roll < cut || planned === 'cut') {
      this.#later(way, this.cut)
      return
    }
    if (roll < cut + lost || planned === 'lost') return
    this.#later(way, go)
    if (roll < cut + lost + doubled || planned === 'doubled') this.#later(way, go)
  }
}
export class FaultyDoor implements Door {
  readonly sent = new Set<string>()
  readonly counts = { calls: 0, lostCalls: 0, lines: 0 }
  readonly #key: string
  readonly #where: () => Office
  readonly #faults: () => Faults
  readonly #rolls: () => number
  readonly #planned: Planned
  readonly #lines = new Set<FaultyLine>()
  constructor(
    key: string,
    seed: number,
    where: () => Office,
    faults: () => Faults,
    planned: Planned = () => undefined,
  ) {
    this.#key = key
    this.#planned = planned
    this.#rolls = seeded(seed)
    this.#where = where
    this.#faults = faults
  }
  cut(): void {
    for (const line of this.#lines) line.cut()
  }
  readonly ask: Door['ask'] = (asked) => Effect.tryPromise({ try: () => this.#ask(asked), catch: failureFrom })
  readonly #ask = async ({ method, path, body, type = 'application/json', connection }: Asked): Promise<Answered> => {
    const { cut, delay } = this.#faults(),
      roll = this.#rolls()
    this.counts.calls++
    if (path === '/v1/edit' && typeof body === 'string') this.#notes(askedChange.exec(body))
    await pause(this.#rolls() * delay)
    if (roll < cut) {
      this.counts.lostCalls++
      throw offline()
    }
    const headers = {
      ...headersOf(this.#key),
      origin: 'http://localhost:4100',
      ...(body === undefined ? {} : { 'content-type': type }),
      ...(connection === undefined ? {} : { [connectionHeader]: connection }),
    }
    const answer = await this.#where().http.fetch(
        new Request(`http://localhost:4100${path}`, {
          method,
          headers,
          ...(body === undefined ? {} : { body: typeof body === 'string' ? body : new Uint8Array(body) }),
        }),
        {},
      ),
      bytes = new Uint8Array(await answer.arrayBuffer())
    if (roll < 2 * cut) {
      this.counts.lostCalls++
      throw offline()
    }
    return {
      status: answer.status,
      header: (name) => answer.headers.get(name) ?? undefined,
      text: () => new TextDecoder().decode(bytes),
      bytes,
    }
  }
  readonly dial = (_path: string, heard: Heard): Line => {
    const line = new FaultyLine(this.#where(), heard, this.#rolls, this.#faults, this.#planned, (ended) => {
      this.#lines.delete(ended)
    })
    this.counts.lines++
    this.#lines.add(line)
    return {
      send: (text) => {
        this.#notes(sentChange.exec(text))
        line.send(text)
      },
      close: line.close,
    }
  }
  readonly whenBack = (): (() => void) => () => undefined
  #notes(found: RegExpExecArray | null): void {
    if (found?.[1] !== undefined) this.sent.add(found[1])
  }
}
