import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { taking } from '@office/core'
import { openFiles } from './changed-in-office.ts'
import { installedOutline } from './outline-install.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, idIn, type Caller } from './test-office.ts'

const target = Schema.Struct({ id: Schema.String.check(Schema.isMinLength(1)), text: Schema.String })
const object = Schema.Struct({ revision: Schema.Int, objects: Schema.Tuple([target]) })
const heading = Schema.Struct({
  id: Schema.String,
  depth: Schema.Int,
  parent: Schema.optional(Schema.String),
  place: Schema.String,
  title: Schema.String,
})
const outline = Schema.Struct({
  revision: Schema.Int,
  outline: Schema.Tuple([
    heading,
    heading,
    heading,
    heading,
    Schema.Struct({ place: Schema.Literal('section 1') }),
    Schema.Struct({ place: Schema.Literal('Document') }),
  ]),
})
const refusal = taking({
  refused: Schema.String,
  message: Schema.String,
  old: Schema.Array(Schema.Never),
  tryAgainIn: Schema.optional(Schema.Undefined),
})
type Request = { readonly id: string; readonly what: 'object' | 'outline'; readonly place?: string }
type Read = (who: Caller, ask: Request) => Promise<unknown>

async function compare(surface: 'sdk' | 'http' | 'mcp', via: (origin: string) => Read) {
  const files = await openFiles()
  try {
    const { boss, origin } = files,
      reader = await agentOf(boss),
      stranger = await agentOf((await company(files.office, 'other')).boss)
    const read = via(origin)
    const id = idIn(await boss.do('create', { type: 'document', title: 'Parts' }))
    const sales = { paragraph: 'Sales', named: 'Heading 1' },
      profit = { paragraph: 'Profit', named: 'Heading 3' }
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: [sales, profit, sales, profit] }])
    const index = new Map<string, number>()
    for (const position of [1, 2, 3, 4]) {
      const [entry] = Schema.decodeUnknownSync(object)(
        await boss.read(id, { what: 'object', place: 'paragraph ' + position }),
      ).objects
      index.set(entry.id, position)
    }
    expect(index.size).toBe(4)
    const position = (key: string) => {
      const number = index.get(key)
      if (number === undefined) throw Error('Unrecognized paragraph in the outline')
      return number
    }
    const rows: {
      readonly surface: string
      readonly operation: string
      readonly expected: unknown
      readonly actual: unknown
    }[] = []
    const record = (operation: string, expected: unknown, actual: unknown) => {
      expect(actual).toEqual(expected)
      rows.push({ surface, operation, expected, actual })
    }
    const before = [
      [1, 1, 'Sales', 1, null],
      [2, 2, 'Profit', 3, 1],
      [3, 3, 'Sales', 1, null],
      [4, 4, 'Profit', 3, 3],
    ]
    async function tree(operation: string, revision: number, expected: typeof before) {
      const reply = Schema.decodeUnknownSync(outline)(await read(reader, { id, what: 'outline' }))
      const [a, b, c, d] = reply.outline
      const entries = [a, b, c, d].map(({ id, place, title, depth, parent }) => [
        position(id),
        position(place),
        title.replace(/ \(heading \d+(?:, page [^)]+)?\)$/u, ''),
        depth,
        parent === undefined ? null : position(parent),
      ])
      record(operation, { revision, entries: expected }, { revision: reply.revision, entries })
      return { a, b, c, d }
    }
    const original = await tree('outline before move', 1, before)
    await boss.edit(id, [{ edit: 'moveBlocks', blocks: [original.a.id, original.b.id], where: 'end' }])
    await tree('outline after move', 2, [...before.slice(2), ...before.slice(0, 2)])
    for (const [name, place, number] of [
      ['moved', original.b.place, 2],
      ['stationary', original.d.place, 4],
    ] as const) {
      const reply = Schema.decodeUnknownSync(object)(await read(reader, { id, what: 'object', place }))
      const [entry] = reply.objects
      record(
        'inspect ' + name,
        { revision: 2, id: number, text: 'Profit' },
        { revision: reply.revision, id: position(entry.id), text: entry.text },
      )
    }
    const denied = Schema.decodeUnknownSync(refusal)(await read(stranger, { id, what: 'outline' }))
    expect(denied.message).not.toMatch(/Sales|Profit/)
    record('outline denied', { refused: 'not_found' }, { refused: denied.refused })
    process.stdout.write('DO16_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((row) => row.actual)
  } finally {
    await files.close()
  }
}

it('W02 T13 reads and denies the same moved outline through an installed typed client [cap:DO-16]', async () => {
  await installedOutline(async (read) => {
    expect(await compare('sdk', () => read)).toHaveLength(5)
  })
}, 120_000)

it('W02 reads and denies the same moved outline over HTTP and MCP [cap:DO-16]', async () => {
  const http = await compare('http', (origin) => (who, ask) => overHttp(who, origin).caller.send('fetch', ask))
  const mcp = await compare('mcp', (origin) => (who, ask) => overMcp(who, origin).send('fetch', ask))
  expect(mcp).toEqual(http)
}, 120_000)
