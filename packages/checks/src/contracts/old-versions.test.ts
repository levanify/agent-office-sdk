import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { contractVersion, refuse } from '@office/core'
import { Versions } from '@office/server'
import { Schema } from 'effect'
import { realOffice, type RealOffice } from '../access/office-with-real-files.ts'
import { Browser, type Page } from '../server/browser.ts'
import { askMcp } from '../server/over-mcp.ts'
import {
  agentOf,
  headersOf,
  company,
  good,
  holding,
  idIn,
  numberIn,
  saying,
  type Company,
} from '../server/test-office.ts'
import { inventedVersions } from './invented-versions.ts'

const Body = Schema.Record(Schema.String, Schema.Unknown),
  version = 'x-office-version',
  [first = '', second = ''] = inventedVersions.map((o) => o.version)
describe('answering old versions', () => {
  let its: RealOffice, acme: Company, book: string
  const keys = { old: '', next: '', now: '' }
  beforeAll(async () => {
    its = await realOffice({ oldVersions: inventedVersions })
    acme = await company(its.office, 'acme')
    book = idIn(await acme.boss.do('create', { type: 'spreadsheet', title: 'Quarter one' }))
    keys.old = await newKey('Accounts')
    keys.next = await newKey('Accounts')
    keys.now = await newKey('Reports')
  }, 600_000)
  afterAll(async () => {
    await its.close()
  })
  const newKey = async (name: string): Promise<string> => (await agentOf(acme.boss, false, name)).key
  const ask = (key: string, action: string, input: object, speaks?: string): Promise<Page> => {
    its.clock.passes(1_000)
    return new Browser(its.origin).post(`/v1/${action}`, input, {
      ...headersOf(key),
      ...(speaks === undefined ? {} : { [version]: speaks }),
    })
  }
  const usesNow = async (): Promise<readonly string[]> =>
    (await its.office.stillInUse()).map((u) => `${u.app} ${u.action} ${u.door} ${u.version}`).toSorted()

  it('C04 answers versions one and two behind as they were answered then, also an edit inside a batch, a refusal and a page of a long list', async () => {
    const made = await Promise.all(
      Array.from({ length: 5 }, (_, i) => acme.boss.do('create', { type: 'spreadsheet', title: `Quarter ${i + 2}` })),
    )
    const oldest = Schema.decodeUnknownSync(Body)(
        (await ask(keys.old, 'search', { text: 'Quarter', limit: 4 }, first)).json,
      ),
      hits = Schema.decodeUnknownSync(Schema.Array(Body))(oldest['hits'])
    expect(hits.map((h) => ['id', 'name', 'type', 'title'].filter((k) => k in h))).toEqual(
      Array.from({ length: 4 }, () => ['id', 'name', 'type']),
    )
    const rest = Schema.decodeUnknownSync(Schema.Array(Body))(
      Schema.decodeUnknownSync(Body)(
        (await ask(keys.old, 'search', { text: 'Quarter', limit: 4, after: oldest['next'] }, first)).json,
      )['hits'],
    )
    expect(new Set([...hits, ...rest].map((h) => h['id']))).toEqual(new Set([book, ...made.map((m) => idIn(m))]))
    expect(
      Object.keys(Schema.decodeUnknownSync(Body)((await ask(keys.old, 'search', { words: 'Quarter' }, second)).json)),
    ).toContain('found')
    const look = Schema.decodeUnknownSync(Body)(
      (await ask(keys.old, 'fetch', { id: book, what: 'outline' }, first)).json,
    )
    const input = {
      id: book,
      changeId: 'g1-old-1',
      request: look['request'],
      seen: [look['seen']],
      baseRevision: numberIn(look),
      edits: [
        { edit: 'setCells', at: 'Sheet1!A2', values: [[8]] },
        { edit: 'writeCells', at: 'Sheet1!A1', cells: [[7]] },
      ],
    }
    const edited = await ask(keys.old, 'edit', input, first),
      again = await ask(
        keys.old,
        'edit',
        { ...input, edits: [input.edits[0], { edit: 'setCells', at: 'Sheet1!A1', values: [[7]] }] },
        contractVersion,
      )
    expect(edited.json).toMatchObject({ status: 'done', revision: numberIn(look) + 1 })
    expect(again.json).toEqual({
      ...Schema.decodeUnknownSync(Body)(edited.json),
      seen: saying(`${idIn(look, 'request')}.`),
    })
    expect((await acme.boss.do('fetch', { id: book, what: 'content', place: 'Sheet1!A1' }))['cells']).toMatchObject([
      [{ value: 7 }],
    ])
    const missing = { id: `a_${'0'.repeat(22)}`, what: 'outline' },
      words = async (speaks: string): Promise<unknown> => {
        const page = await ask(keys.old, 'fetch', missing, speaks)
        return [
          page.status,
          Schema.decodeUnknownSync(Body)(Schema.decodeUnknownSync(Body)(page.json)['error'])['refused'],
        ]
      }
    expect([await words(first), await words(second), await words(contractVersion)]).toEqual([
      [404, 'gone'],
      [404, 'missing'],
      [404, 'not_found'],
    ])
  })
  it('C04 keeps each integration on the version it first used, also with a new key, until it names another one', async () => {
    expect((await ask(keys.next, 'search', { text: 'Quarter' })).headers.get(version)).toBe(first)
    expect(Schema.decodeUnknownSync(Body)((await ask(keys.next, 'search', { text: 'Quarter' })).json)['hits']).toEqual(
      holding({ name: 'Quarter 2' }),
    )
    expect(
      Schema.decodeUnknownSync(Body)((await ask(keys.next, 'search', { query: 'Quarter' }, contractVersion)).json)[
        'results'
      ],
    ).toEqual(holding({ title: 'Quarter 2' }))
    expect((await ask(keys.next, 'search', { text: 'Quarter' })).headers.get(version)).toBe(first)
    expect((await ask(keys.now, 'search', { query: 'Quarter' })).headers.get(version)).toBe(contractVersion)
    expect(
      (await new Browser(its.origin).post('/v1/search', { query: 'Quarter' }, acme.boss.shows)).headers.get(version),
    ).toBe(contractVersion)
    const unknown = await ask(keys.now, 'search', { query: 'Quarter' }, '2031-01-01')
    expect([unknown.status, unknown.headers.get(version), unknown.json]).toEqual([
      422,
      contractVersion,
      { error: { refused: 'unsupported', message: saying(`We speak ${first}, ${second}, ${contractVersion}`) } },
    ])
    expect((await new Browser(its.origin).post('/v1/search', {}, { authorization: 'Bearer wrong' })).status).toBe(401)
    expect(
      Schema.decodeUnknownSync(Body)((await new Browser(its.origin).get('/v1/description')).json)['speaks'],
    ).toEqual([first, second, contractVersion])
  })
  it('C06 says in each reply when an old version ends, and nothing for a version that still has its 24 months', async () => {
    const ends = async (speaks: string): Promise<readonly (string | null)[]> => {
      const { headers } = await ask(keys.old, 'fetch', { id: book }, speaks)
      return [headers.get('deprecation'), headers.get('sunset')]
    }
    expect(await ends(first)).toEqual([`@${Date.UTC(2025, 2, 1) / 1_000}`, 'Mon, 31 Jan 2028 00:00:00 GMT'])
    expect(await ends(second)).toEqual([null, null])
    expect(await ends(contractVersion)).toEqual([null, null])
    its.clock.passes(750 * 86_400_000)
    expect(await ends(second)).toEqual([`@${Date.UTC(2026, 11, 19) / 1_000}`, null])
  })
  it('C06 refuses to end a version before its 24 months, and a list in the wrong order', () => {
    const [oldest, middle] = inventedVersions
    if (oldest === undefined || middle === undefined) throw new Error('Two versions were expected')
    expect(() => new Versions([oldest, { ...middle, ends: '2028-12-18' }], () => new Date())).toThrow(
      expect.objectContaining({ code: 'too_early' }),
    )
    expect(() => new Versions([middle, oldest], () => new Date())).toThrow(expect.objectContaining({ code: 'order' }))
    expect(
      good(new Versions([oldest, middle], () => new Date()).spoken(second)).answer('fetch', refuse('not_found', 'x')),
    ).toMatchObject({ refused: 'missing' })
  })
  it('C06 knows which customers still use a version or an action, for 400 days, so that a job that runs once a year counts', async () => {
    await askMcp(its.origin, keys.now, 'tools/call', { name: 'search', arguments: { query: 'Quarter' } })
    expect(await usesNow()).toEqual(
      expect.arrayContaining([
        `Accounts edit http ${first}`,
        `Accounts search http ${second}`,
        `Reports search http ${contractVersion}`,
        `Reports search mcp ${contractVersion}`,
      ]),
    )
    expect((await usesNow()).some((u) => /merge|^Agent Office/.test(u))).toBe(false)
    await its.place.database.ask("update action_use set last_on = current_date - 366 where action = 'edit'")
    await its.place.database.ask("update action_use set last_on = current_date - 401 where action = 'search'")
    expect((await usesNow()).filter((u) => / (edit|search) /.test(u))).toEqual([
      expect.stringContaining('edit http'),
      expect.stringContaining('edit http'),
    ])
    its.clock.passes(86_400_000)
    await ask(keys.now, 'search', { query: 'Quarter' })
    expect((await usesNow()).filter((u) => u.includes(' search '))).toEqual([`Reports search http ${contractVersion}`])
  })
})
