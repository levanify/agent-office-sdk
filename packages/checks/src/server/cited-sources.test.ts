import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { fileWorkers, joinedTypes, type Office } from '@office/server'
import { Browser } from './browser.ts'
import {
  company,
  whomOf,
  good,
  idIn,
  joins,
  listIn,
  makePlace,
  openOffice,
  saying,
  type Caller,
  type Company,
  type Place,
} from './test-office.ts'

const fontFolder = new URL('../../../draw/fonts/', import.meta.url),
  Step = giving({ place: Schema.String, from: Schema.String, id: Schema.optional(Schema.String) })
const filing = (pages: number): Uint8Array =>
  new TextEncoder().encode(
    `%PDF-1.4\n1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj\n2 0 obj << /Type /Pages /Kids [${Array.from({ length: pages }, (_, n) => `${n + 3} 0 R`).join(' ')}] /Count ${pages} >> endobj\n${Array.from({ length: pages }, (_, n) => `${n + 3} 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 100 100] >> endobj\n`).join('')}trailer << /Root 1 0 R >>\n%%EOF\n`,
  )
describe('filings that numbers are traced to', () => {
  let place: Place, office: Office, acme: Company, ben: Caller, origin: string
  beforeAll(async () => {
    place = await makePlace()
    const first = openOffice(place),
      { port } = await first.listen({ port: 0 }),
      report = (error: unknown): void => {
        process.stderr.write(`${String(error)}\n`)
      }
    await first.close()
    origin = `http://127.0.0.1:${port}`
    office = openOffice(place, {
      origin,
      report,
      types: await joinedTypes(fontFolder),
      workshop: fileWorkers(fontFolder, report, { workers: 1 }),
    })
    await office.listen({ port })
    acme = await company(office, 'acme')
    ben = await joins(office, acme, 'ben')
  }, 60_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })
  const sends = async (who: Caller, name: string, bytes: Uint8Array): Promise<string> => {
    const sent = await who.do('upload', { name, size: bytes.length })
    await fetch(idIn(sent, 'url'), {
      method: 'PUT',
      body: Buffer.from(bytes),
      headers: { 'content-type': 'application/octet-stream' },
    })
    return idIn(sent, 'uploadId')
  }
  const opens = (who: Caller, id: string) => new Browser(origin).get(`/v1/sources/${id}`, who.shows)
  const model = async (): Promise<string> => {
    const id = idIn(await acme.boss.do('create', { type: 'spreadsheet', title: 'Model' }))
    await acme.boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [['Revenue', 60]] }])
    return id
  }
  const cite = (id: string, upload: string, page?: number, who = acme.boss) =>
    who.tryEdit(id, [
      { edit: 'citeSource', at: 'Sheet1!B1', upload, quote: '60', ...(page === undefined ? {} : { page }) },
    ])

  it('L09 cites a page of a filing with 400 pages, names it in the trace, and opens it for everybody who may open the file', async () => {
    const id = await model(),
      bytes = filing(400),
      source = await sends(acme.boss, 'Annual report (2026).pdf', bytes)
    expect(await cite(id, source, 401)).toMatchObject({ refused: 'invalid', message: saying('400 pages') })
    expect(await cite(id, source, 400)).toMatchObject({ status: 'done' })
    const [step] = listIn(
      await acme.boss.do('fetch', { id, what: 'trace', place: 'Sheet1!B1' }),
      'sources',
      Step,
    ).filter((s) => s.id === source)
    expect(step?.from).toContain('"Annual report (2026).pdf", page 400')
    expect((await opens(ben, source)).status).toBe(404)
    good(
      await acme.boss.approve(
        await acme.boss.send('share', {
          id,
          change: { kind: 'give', to: whomOf(acme, 'ben'), role: 'viewer' },
          changeId: acme.boss.changeId(),
        }),
      ),
    )
    const page = await opens(ben, source)
    expect([
      page.status,
      page.headers.get('content-type'),
      page.headers.get('x-office-pages'),
      page.text.length,
    ]).toEqual([200, 'application/pdf', '400', bytes.length])
    expect(page.headers.get('content-disposition')).toMatch(/^inline/)
  })
  it('L09 refuses a source that is not here, that somebody else sent, that has not arrived, or that has no pages', async () => {
    const id = await model(),
      his = await sends(ben, 'his.pdf', filing(3)),
      empty = idIn(await acme.boss.do('upload', { name: 'later.pdf', size: 10 }), 'uploadId'),
      words = await sends(acme.boss, 'words.txt', new TextEncoder().encode('60')),
      other = await model()
    for (const [upload, page] of [
      ['up_nothing', 1],
      [his, 1],
      ['a_nothing', undefined],
    ] as const)
      expect(await cite(id, upload, page)).toMatchObject({ refused: 'not_allowed' })
    expect(await cite(id, empty, 1)).toMatchObject({ refused: 'invalid', message: saying('not arrived') })
    expect(await cite(id, words)).toMatchObject({ refused: 'unsupported', message: saying('not a PDF') })
    expect(await cite(id, other, 2)).toMatchObject({ refused: 'invalid' })
    expect(await cite(id, other)).toMatchObject({ status: 'done' })
    const locked = await sends(acme.boss, 'locked.pdf', new TextEncoder().encode('%PDF-1.7 something nobody can read'))
    expect(await cite(id, locked, 1)).toMatchObject({ refused: 'unsupported' })
    expect(await cite(id, locked)).toMatchObject({ status: 'done' })
  })
  it('L05 keeps a filing as long as a file cites it, also in a copy, and deletes it with the last one', async () => {
    const id = await model(),
      source = await sends(acme.boss, 'kept.pdf', filing(2))
    expect(await cite(id, source, 2)).toMatchObject({ status: 'done' })
    const copy = idIn(await acme.boss.do('create', { type: 'spreadsheet', title: 'Copy', from: id })),
      passes = async (days: number): Promise<void> => {
        for (const [table, column] of [
          ['upload', 'ends_at'],
          ['upload', 'arrived_at'],
          ['source_file', 'added_at'],
          ['artifact', 'gone_at'],
          ['job', 'due_at'],
        ] as const)
          await place.database.ask(`update ${table} set ${column} = ${column} - make_interval(days => $1)`, [days])
        await office.care.clean()
        await office.care.clean()
      }
    await passes(3)
    expect((await opens(acme.boss, source)).status).toBe(200)
    good(await acme.boss.approve(await acme.boss.send('delete', { id, changeId: acme.boss.changeId() })))
    await passes(31)
    expect((await opens(acme.boss, source)).status).toBe(200)
    good(await acme.boss.approve(await acme.boss.send('delete', { id: copy, changeId: acme.boss.changeId() })))
    await passes(31)
    expect((await opens(acme.boss, source)).status).toBe(404)
  })
})
