import { vi } from 'vitest'
import { Effect, Schema } from 'effect'
import { giving } from '@office/core'
import { Connection, type OpenerOf } from './connection.ts'
import type { Answered, Asked, Door } from './door.ts'
import { offline } from './failure.ts'
import { FileConnection } from './file-connection.ts'
import { Office } from './office.ts'
import { fromPromise, promised } from './page-runner.ts'
import { publishedConnection } from './published-connection.ts'
import { page, type Page, type Reader } from './small-page-cases.ts'
import { until } from './small-answer-cases.ts'
import { SmallServer } from './small-server-cases.ts'

export class SmallOffice {
  readonly server: SmallServer
  readonly office: Office
  readonly connection: Connection
  #person = 'ana'
  #waits: ((answer: string) => void)[] = []
  #holdsMe = false
  #closed: string | undefined
  #onlyReads = false
  constructor(server = new SmallServer(), signIn?: () => Promise<string>) {
    vi.stubGlobal('window', Object.assign(new EventTarget(), {}))
    vi.stubGlobal('document', Object.assign(new EventTarget(), { visibilityState: 'visible' }))
    this.server = server
    this.office = new Office({ server: 'http://localhost', signIn })
    const opener: OpenerOf = (parts) =>
        Effect.sync(() => ({
          host: new FileConnection<Reader, Page>({ ...parts, type: page }),
          editor: () => null,
        })),
      opens = Effect.succeed(opener)
    this.connection = Office.connected(
      this.office,
      (office) => new Connection(office, this.#door(), () => ({ spreadsheet: opens, deck: opens, document: opens })),
      publishedConnection,
    )
  }
  readonly me = (person: string): string =>
    JSON.stringify({
      person: { id: person, name: person, colour: '#000' },
      organisation: { id: 'o_1', name: 'One' },
      session: 's_1',
      administrator: true,
      generation: 'g1',
      onlyReads: this.#onlyReads,
    })
  readonly answerMe = (at: number, person: string): void => {
    this.#waits[at]?.(this.me(person))
  }
  readonly becomes = (person: string): void => {
    this.#person = person
  }
  readonly closes = (says: string | undefined): void => {
    this.#closed = says
  }
  readonly onlyReads = (on: boolean): void => {
    this.#onlyReads = on
  }
  readonly holdMe = (): void => {
    this.#holdsMe = true
  }
  get asked(): number {
    return this.#waits.length
  }
  fileOf(id: string): ReturnType<Connection['file']> {
    return this.connection.file(id)
  }
  async opened(id: string): Promise<FileConnection<Reader, Page>['view']> {
    this.office.open(id)
    const file = this.fileOf(id)
    await until(() => {
      const now = file.view()
      return now.state === 'open' && now.opened.host.view().connected
    }, `${id} is open`)
    const now = file.view()
    if (now.state !== 'open') throw new Error('It is not open')
    return Schema.decodeUnknownSync(Schema.declare((_view): _view is FileConnection<Reader, Page>['view'] => true))(
      now.opened.host.view,
    )
  }
  type(id: string, key: string, value: number): void {
    const now = this.fileOf(id).view()
    if (now.state === 'open') now.opened.host.edit([{ edit: 'write', key, value }], `Wrote ${value}`)
  }

  #door(): Door {
    const door = this.server.doorFor('ana', 'ana')
    return { ...door, ask: (asked) => fromPromise(() => this.#answer(asked, door)) }
  }
  async #answer(asked: Asked, door: Door): Promise<Answered> {
    const { path, body } = asked,
      said = Schema.decodeUnknownSync(giving({ what: Schema.optional(Schema.String) }))(
        JSON.parse(typeof body === 'string' ? body : '{}'),
      )
    const known = { request: 'q_1', seen: 'q_1.1', generation: 'g1' },
      give = (text: string): Answered => ({
        status: 200,
        header: () => undefined,
        text: () => text,
        bytes: new Uint8Array(),
      })
    if (!this.server.up) throw offline()
    if (path.startsWith('/v1/places'))
      return asked.method === 'POST'
        ? give('true')
        : give(
            JSON.stringify({
              places:
                this.#closed === undefined
                  ? []
                  : [
                      { id: 'o_1', name: 'One', kind: 'organisation' },
                      { id: 'o_2', name: 'Two', kind: 'organisation' },
                    ],
            }),
          )
    if (this.#closed !== undefined && path.startsWith('/v1/'))
      return { ...give(JSON.stringify({ error: { refused: 'closed', message: this.#closed } })), status: 401 }
    if (path === '/v1/me')
      return give(
        this.#holdsMe
          ? await new Promise<string>((go) => {
              this.#waits = [...this.#waits, go]
            })
          : this.me(this.#person),
      )
    if (path === '/v1/ticket') return give('{"ticket":"t"}')
    if (path === '/access/signout') return give('')
    if (path === '/v1/people')
      return give(
        JSON.stringify({
          people: [{ id: this.#person, name: this.#person, colour: '#000', principal: `member:o_1:${this.#person}` }],
        }),
      )
    if (path === '/v1/search')
      return give(JSON.stringify({ results: [{ id: 'w_1', type: 'workspace', title: 'All' }], ...known }))
    if (said.what === 'items')
      return give(
        JSON.stringify({
          id: 'w_1',
          type: 'workspace',
          what: 'items',
          revision: 1,
          items: [{ id: `a_${this.#person}`, type: 'deck', title: `Private to ${this.#person}` }],
          ...known,
        }),
      )
    if (said.what === 'edits')
      return give(JSON.stringify({ id: 'a_1', type: 'spreadsheet', what: 'edits', revision: 1, edits: [], ...known }))
    return promised(door.ask(asked))
  }
}
