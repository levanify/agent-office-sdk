import { randomUUID } from 'node:crypto'
import { afterAll, beforeAll, beforeEach, describe, expect, it } from 'vitest'
import type { ActionName } from '@office/core'
import { Schema } from 'effect'
import { Browser } from '../server/browser.ts'
import { company, idIn, numberIn, type Company } from '../server/test-office.ts'
import { realOffice, type RealOffice } from './office-with-real-files.ts'

type Input = Readonly<Record<string, unknown>>
const nothing = String.fromCharCode(0),
  half = String.fromCharCode(0xd800),
  hostile: readonly (readonly [string, unknown])[] = [
    ['a zero character', `a${nothing}b`],
    ['half a character', `a${half}b`],
    ['a very long text', 'x'.repeat(300_000)],
    ['a path', '../../../../etc/passwd'],
    ['a pattern', `${'('.repeat(40)}a+${')+'.repeat(40)}`],
    ['a query of signs', `' or 1=1; -- & | ! :* <-> %_\\`],
    ['nothing', ''],
    ['a number', 1e308],
    ['a list', [[[]]]],
    ['a prototype', { __proto__: 1, constructor: { prototype: 1 } }],
    ['control characters', [...Array(32).keys()].map((code) => String.fromCharCode(code)).join('')],
    ['right to left', '\u202Egpj.exe'],
  ]
const fields = [
  'email',
  'password',
  'name',
  'arrival',
  'organisation',
  'code',
  'client_id',
  'refresh_token',
  'token',
  'code_verifier',
  'redirect_uri',
  'next',
  'key',
  'invite',
]
const fieldsOf = Schema.Record(Schema.String, Schema.Unknown)
function* spoiled(input: Input, wrong: unknown): Generator<Input> {
  for (const [name, value] of Object.entries(input)) {
    yield { ...input, [name]: wrong }
    if (Array.isArray(value))
      for (const [at, item] of value.entries()) {
        yield { ...input, [name]: value.with(at, wrong) }
        if (typeof item === 'object' && item !== null && !Array.isArray(item))
          for (const inside of spoiled(Schema.decodeUnknownSync(fieldsOf)(item), wrong))
            yield { ...input, [name]: value.with(at, inside) }
      }
    else if (typeof value === 'object' && value !== null)
      for (const inside of spoiled(Schema.decodeUnknownSync(fieldsOf)(value), wrong)) yield { ...input, [name]: inside }
  }
}
describe('texts made to break something', () => {
  let its: RealOffice, acme: Company, web: Browser, inputs: Readonly<Record<ActionName, readonly Input[]>>
  beforeAll(async () => {
    its = await realOffice()
    acme = await company(its.office, 'acme')
    web = new Browser(its.origin)
    const { boss } = acme,
      book = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Book' })),
      deck = idIn(await boss.do('create', { type: 'deck', title: 'Deck' })),
      report = idIn(await boss.do('create', { type: 'document', title: 'Report' }))
    const look = await boss.do('fetch', { id: book, what: 'outline' }),
      based = { request: idIn(look, 'request'), seen: [idIn(look, 'seen')], baseRevision: numberIn(look) }
    const edits = [
      { edit: 'setCells', at: 'Sheet1!A1', values: [['a', '=B1*2']] },
      { edit: 'addComment', at: 'Sheet1!A1', text: 'x' },
      { edit: 'renameSheet', sheet: 'Sheet1', name: 'Other' },
    ]
    inputs = {
      session: [
        {
          id: deck,
          command: { action: 'send', session: 'show', sequence: 1, control: { action: 'jump', slide: 'one' } },
        },
      ],
      fetch: [
        { id: book, what: 'content', place: 'Sheet1!A1', after: 'x', limit: 10 },
        { id: deck, what: 'comparison', since: 0, after: 'x' },
        { id: report, what: 'trace', place: 'x' },
        { id: book, what: 'history', after: 'x' },
        { id: acme.shared, what: 'content', after: 'x' },
      ],
      search: [{ query: 'x', where: acme.shared, type: 'deck', after: 'x', limit: 3 }],
      download: [{ id: book, format: 'csv', place: 'Sheet1' }],
      open: [{ id: book, place: 'Sheet1!A1' }],
      upload: [{ name: 'x.xlsx', size: 4, in: acme.shared }],
      create: [
        { type: 'document', title: 'x', in: acme.shared },
        { type: 'spreadsheet', title: 'x', from: book },
      ],
      edit: [
        { id: book, ...based, edits },
        { id: deck, ...based, edits: [{ edit: 'setText', at: 'Slide 1', text: 'x' }] },
        { id: acme.shared, ...based, edits: [{ edit: 'addFolder', name: 'x' }] },
      ],
      undo: [{ of: ['x'] }],
      restore: [{ id: book, revision: 1, baseRevision: 1 }],
      merge: [{ id: book, draft: 'x', baseRevision: 1 }],
      share: [{ id: book, change: { kind: 'give', to: 'a@acme.test', role: 'viewer' } }],
      delete: [{ id: 'x' }],
      decide: [{ id: 'x', decisions: [{ item: 'x', choice: 'approve' }] }],
    }
  }, 60_000)
  beforeEach(() => {
    its.clock.passes(61_000)
  })
  afterAll(async () => {
    await its.close()
  })
  const reads: ReadonlySet<string> = new Set(['fetch', 'search', 'download', 'open'])
  it.each(hostile)(
    'V11 answers %s in any place of any action with a plain word, at once',
    async (_name, wrong) => {
      const broken: string[] = [],
        before = its.noted.length
      for (const [name, its] of Object.entries(inputs))
        for (const input of its)
          for (const bad of spoiled(reads.has(name) ? input : { changeId: `g1-${randomUUID()}`, ...input }, wrong)) {
            const from = performance.now(),
              page = await web.post(`/v1/${name}`, bad, acme.boss.shows),
              took = performance.now() - from
            if (page.status >= 500 || page.status === 429 || took > 2_000 || page.text.length > 60_000)
              broken.push(
                `${name} ${page.status} ${Math.round(took)} ms ${page.text.length} bytes: ${JSON.stringify(bad).slice(0, 160)}`,
              )
          }
      expect(broken).toEqual([])
      expect(its.noted.slice(before)).toEqual([])
    },
    60_000,
  )
  it.each([
    ['/v1/access/%00', 'GET'],
    ['/v1/files/a%00b/snapshot', 'GET'],
    ['/access/signin?return=%00', 'GET'],
    ['/v1/sharing/%00?search=%00', 'GET'],
    ['/v1/approvals/%ED%A0%80', 'GET'],
    ['/v1/files/%', 'GET'],
    ['/v1/sharing/%00', 'POST'],
  ])('V11 answers the address %s without an error of ours', async (path, method) => {
    const before = its.noted.length,
      page = await web.send(method, path, undefined, acme.boss.shows)
    expect(page.status).toBeLessThan(500)
    expect(its.noted.slice(before)).toEqual([])
  })
  it.each(['/access/signout', '/organisation/delete', '/organisation/move', '/organisation/back'])(
    'V11 answers a form for %s full of odd characters without an error of ours',
    async (path) => {
      const before = its.noted.length
      for (const odd of [nothing, half, '\u202E', 'x'.repeat(40_000)]) {
        const page = await web.post(path, new URLSearchParams(fields.map((field) => [field, odd])))
        expect([odd.length, page.status < 500]).toEqual([odd.length, true])
      }
      expect(its.noted.slice(before)).toEqual([])
    },
  )
  it('V11 refuses JSON nested very deeply or with very many values, before it is read', async () => {
    const send = async (body: string): Promise<readonly [number, number]> => {
      const from = performance.now(),
        answer = await fetch(`${its.origin}/v1/search`, {
          method: 'POST',
          body,
          headers: { 'content-type': 'application/json', ...acme.boss.shows },
        })
      await answer.text()
      return [answer.status, performance.now() - from]
    }
    const [deep, deepTook] = await send('['.repeat(4_000_000)),
      [many, manyTook] = await send(`[${'0,'.repeat(3_900_000)}0]`),
      [broken] = await send('{"query": "a')
    expect([deep, many, broken]).toEqual([400, 413, 400])
    expect(deepTook + manyTook).toBeLessThan(2_000)
  })
})
