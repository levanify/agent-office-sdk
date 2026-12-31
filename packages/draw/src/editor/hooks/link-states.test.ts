import { Schema } from 'effect'
import type { FileHost } from '@office/core'
import { describe, expect, it } from 'vitest'
import { Link } from '../../model/margin.ts'
import { Lifetime } from './lifetime.ts'
import { LinkStates } from './link-states.ts'

interface Read {
  readonly margin: { readonly links: readonly Link[] }
  readonly addressOf: (at: Link['at']) => string
}
const link = (artifact: string, revision: number): Link =>
  Schema.decodeUnknownSync(Link)({
    id: 'l_one',
    at: 'k_1',
    kind: 'derived_from',
    artifact,
    address: 'Sales!B4',
    revision,
    mark: 'm1',
    value: 4,
    shown: '4',
    state: 'current',
  })
const answer = (artifact: string, state: string, revision = 1): unknown => ({
  revision,
  sources: [{ place: 'body/1', link: 'l_one', id: artifact, from: 'Sales!B4 in "Budget"', value: '4', state }],
})
const page = (): EventTarget & { readonly visibilityState: 'visible' } =>
  Object.assign(new EventTarget(), { visibilityState: 'visible' as const })
class File {
  #links: readonly Link[] = [link('a_one', 1)]
  #waiting: number
  #told = (): void => undefined
  #version = 0
  readonly #asked: ((reply: unknown) => void)[] = []
  readonly #listeners = new Set<() => void>()
  readonly host: Pick<FileHost<Read>, 'view' | 'subscribe' | 'ask'> = {
    view: () => ({
      id: 'a_me',
      reader: { margin: { links: this.#links }, addressOf: () => 'body/1' },
      version: this.#version,
      revision: 1,
      title: '',
      role: 'owner',
      me: undefined,
      people: [],
      held: new Map(),
      waiting: this.#waiting,
      unfinished: 0,
      connected: true,
      line: 'connected',
      canUndo: false,
      canRedo: false,
      lost: [],
      notices: [],
    }),
    subscribe: (go) => {
      this.#listeners.add(go)
      return () => this.#listeners.delete(go)
    },
    ask: (_action, _input, reply) =>
      new Promise((go) => {
        this.#asked.push((said) => {
          go(Schema.decodeUnknownSync(reply)(said))
        })
      }),
  }
  readonly states = new LinkStates(
    this.host,
    () => undefined,
    () => {
      this.#told()
    },
  )
  readonly lifetime = new Lifetime()
  constructor(waiting: number) {
    this.#waiting = waiting
  }
  get links(): readonly Link[] {
    return this.#links
  }
  get asked(): number {
    return this.#asked.length
  }
  readonly changes = (links: readonly Link[], waiting: number): void => {
    this.#links = links
    this.#waiting = waiting
    this.#version++
    for (const go of this.#listeners) go()
  }
  readonly answers = async (said: unknown): Promise<void> => {
    await new Promise<void>((go) => {
      this.#told = go
      this.#asked.shift()?.(said)
    })
  }
  get state(): string | undefined {
    return this.states.all[0]?.state
  }
}
const opened = (): File => {
  const file = new File(0)
  file.states.begin(file.lifetime, page())
  return file
}
describe('is a linked number still the number of its source', () => {
  it('L11 shows what the server found for this very link', async () => {
    const file = opened()
    expect(file.state).toBe('not_checked_yet')
    await file.answers(answer('a_one', 'changed'))
    expect(file.state).toBe('changed')
    expect(file.states.all[0]?.file).toBe('Budget')
    file.lifetime.close()
  })
  it('L11 does not take the answer about the source before for the new source of the same cell', async () => {
    const file = opened()
    file.changes([link('a_two', 1)], 1)
    await file.answers(answer('a_one', 'current'))
    expect(file.state).toBe('not_checked_yet')
    file.lifetime.close()
  })
  it('L11 does not call a number up to date before it was looked at, also when others were', async () => {
    const file = opened()
    await file.answers(answer('a_one', 'current'))
    expect(file.state).toBe('current')
    file.changes([link('a_one', 2)], 0)
    expect(file.state).toBe('not_checked_yet')
    file.lifetime.close()
  })
  it('L11 asks only when the server has what is on the page', () => {
    const file = new File(1)
    file.states.begin(file.lifetime, page())
    expect(file.asked).toBe(0)
    file.changes(file.links, 0)
    expect(file.asked).toBe(1)
    file.lifetime.close()
  })
})
