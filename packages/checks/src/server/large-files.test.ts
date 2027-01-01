import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving, isRefusal, refuse, type Refusal } from '@office/core'
import { fileWorkers, joinedTypes, WorkerPool, type Office, type Reply } from '@office/server'
import {
  company,
  good,
  idIn,
  joins,
  listIn,
  makePlace,
  numberIn,
  openOffice,
  saying,
  type Caller,
  type Company,
  type Place,
} from './test-office.ts'

const fontFolder = new URL('../../../draw/fonts/', import.meta.url)
const portFor = async (place: Place): Promise<number> => {
  const first = openOffice(place),
    { port } = await first.listen({ port: 0 })
  await first.close()
  return port
}
const sendFile = async (who: Caller, name: string, bytes: Uint8Array): Promise<string> => {
  const sent = await who.do('upload', { name, size: bytes.length }),
    arrived = await fetch(idIn(sent, 'url'), {
      method: 'PUT',
      body: new Uint8Array(bytes),
      headers: { 'content-type': 'application/octet-stream' },
    })
  expect(arrived.status).toBe(200)
  return idIn(sent, 'uploadId')
}
const basisOf = (look: Reply) => ({
  request: idIn(look, 'request'),
  seen: [idIn(look, 'seen')],
  baseRevision: numberIn(look),
})
describe('files that are hard to read', () => {
  let place: Place, office: Office, acme: Company, ben: Caller
  const told: string[] = []
  beforeAll(async () => {
    place = await makePlace()
    const report = (error: unknown): void => {
        told.push(String(error))
      },
      port = await portFor(place)
    office = openOffice(place, {
      origin: `http://127.0.0.1:${port}`,
      report,
      workshop: new WorkerPool({
        entry: new URL('./notes-worker.ts', import.meta.url),
        report,
        seconds: 20,
        secondsToStart: 300,
        megabytes: 384,
      }),
    })
    await office.listen({ port })
    acme = await company(office, 'acme')
    ben = await joins(office, acme, 'ben', 'editor')
  }, 300_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })
  const create = async (name: string, text = 'one\n2'): Promise<Reply | Refusal> =>
    acme.boss.send('create', {
      type: 'document',
      title: name,
      from: await sendFile(acme.boss, name, new TextEncoder().encode(text)),
      in: acme.shared,
      changeId: acme.boss.changeId(),
    })
  const stillWorks = async (): Promise<void> => {
    expect(await acme.boss.lines(idIn(good(await create('fine.txt'))))).toEqual(['one', '2'])
  }

  it.each([
    ['endless.txt', 'took_too_long', 'nothing was changed'],
    ['hungry.txt', 'too_large', '384 MB'],
    ['outside.txt', 'too_large', '384 MB'],
  ])(
    'T14 refuses %s in clear words, and goes on with the next file',
    async (name, refused, words) => {
      expect(await create(name)).toMatchObject({ refused, message: saying(words) })
      await stillWorks()
    },
    240_000,
  )
  it('T14 says that a file is damaged, and tells the operator why', async () => {
    expect(await create('throws.txt')).toMatchObject({ refused: 'invalid', message: saying('damaged') })
    expect(told).toContainEqual(saying('An unforeseen part'))
    await stillWorks()
  }, 240_000)
  it('T14 goes on when a file kills its worker', async () => {
    await expect(create('dies.txt')).rejects.toThrow()
    await stillWorks()
  }, 240_000)
  it('R05 lets others edit while two files keep both workers busy', async () => {
    const id = await ben.note('Meanwhile', ['a'], acme.shared)
    const editing = async (): Promise<number> => {
      const from = performance.now()
      for (let n = 0; n < 20; n++) await ben.edit(id, [{ edit: 'setLine', at: 'L1', to: { text: `${n}` } }])
      return performance.now() - from
    }
    const alone = await editing(),
      hard = Promise.all([create('endless.txt'), create('endless.txt')]),
      meanwhile = await editing()
    expect((await hard).every((r) => isRefusal(r) && r.refused === 'took_too_long')).toBe(true)
    expect(await ben.lines(id)).toEqual(['19'])
    expect(meanwhile).toBeLessThan(Math.max(8_000, alone * 4))
  }, 240_000)
})
describe('spreadsheets worked out in workers', () => {
  let place: Place, office: Office, acme: Company
  beforeAll(async () => {
    place = await makePlace()
    const report = (error: unknown): void => {
        process.stderr.write(`${String(error)}\n`)
      },
      port = await portFor(place)
    office = openOffice(place, {
      origin: `http://127.0.0.1:${port}`,
      report,
      types: await joinedTypes(fontFolder),
      workshop: fileWorkers(fontFolder, report, { secondsToStart: 300 }),
    })
    await office.listen({ port })
    acme = await company(office, 'acme')
  }, 300_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })
  const bytesAt = async (reply: Reply): Promise<Uint8Array> =>
      new Uint8Array(await (await fetch(idIn(reply, 'url'))).arrayBuffer()),
    Cells = Schema.Array(giving({ value: Schema.Unknown }))

  it('T14 makes Excel, PDF and PNG of the newest version, and reads the Excel file again', async () => {
    const { boss } = acme,
      id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Plan', in: acme.shared }))
    await boss.edit(id, [
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Region', 1],
          ['Total', '=B1*2'],
        ],
      },
    ])
    await bytesAt(await boss.do('download', { id, format: 'office' }))
    await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[21]] }])
    const made = await Promise.all(
        ['office', 'pdf', 'png'].map(async (format) => bytesAt(await boss.do('download', { id, format }))),
      ),
      [xlsx = new Uint8Array()] = made
    expect(made.map((b) => Buffer.from(b.subarray(0, 4)).toString('latin1'))).toEqual([
      'PK\u0003\u0004',
      '%PDF',
      '\u0089PNG',
    ])
    const again = idIn(
      await boss.do('create', {
        type: 'spreadsheet',
        title: 'Again',
        from: await sendFile(boss, 'Plan.xlsx', xlsx),
        in: acme.shared,
      }),
    )
    expect(listIn(await boss.read(again, { place: 'Sheet1!B1:B2' }), 'cells', Cells).map(([c]) => c?.value)).toEqual([
      21, 42,
    ])
    const copied = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Copy', from: again, in: acme.shared }))
    expect(listIn(await boss.read(copied, { place: 'Sheet1!B1:B2' }), 'cells', Cells).map(([c]) => c?.value)).toEqual([
      21, 42,
    ])
  }, 60_000)
  it.each(['Prices, Ω.csv', 'Prices.v2.CSV'])(
    'T14 gives %s back as it arrived, also after edits',
    async (name) => {
      const { boss } = acme,
        bytes = new TextEncoder().encode('\uFEFFItem;Price\r\nBolt;1,5\r\n'),
        id = idIn(
          await boss.do('create', {
            type: 'spreadsheet',
            title: 'Prices',
            from: await sendFile(boss, name, bytes),
            in: acme.shared,
          }),
        )
      await boss.do('edit', { id, ...basisOf(await boss.read(id)), edits: [{ edit: 'rename', title: 'Other name' }] })
      const answer = await fetch(idIn(await boss.do('download', { id, format: 'original' }), 'url'))
      expect(decodeURIComponent(answer.headers.get('content-disposition')?.split("UTF-8''")[1] ?? '')).toBe(name)
      expect(new Uint8Array(await answer.arrayBuffer())).toEqual(bytes)
    },
    60_000,
  )
  it('T14 gives the file back as it was uploaded although no worker can check it, and says so [cap:WORK-H1]', async () => {
    const inner = fileWorkers(fontFolder, () => undefined, { secondsToStart: 300 }),
      port = await portFor(place)
    const run: typeof inner.run = async (name, takes, whose) =>
      String(name) === 'write'
        ? refuse('too_large', 'This needs more memory than a worker has')
        : inner.run(name, takes, whose)
    const small = openOffice(place, {
      origin: `http://127.0.0.1:${port}`,
      types: await joinedTypes(fontFolder),
      workshop: { run, close: inner.close },
    })
    await small.listen({ port })
    try {
      const boss = acme.boss.on(small),
        bytes = new TextEncoder().encode('Item;Price\r\nBolt;1\r\n'),
        id = idIn(
          await boss.do('create', {
            type: 'spreadsheet',
            title: 'Large',
            from: await sendFile(boss, 'Large.csv', bytes),
            in: acme.shared,
          }),
        )
      const original = await boss.do('download', { id, format: 'original' })
      expect(original['notes']).toHaveLength(2)
      expect(await bytesAt(original)).toEqual(bytes)
      expect(await boss.send('download', { id, format: 'office' })).toMatchObject({ refused: 'too_large' })
    } finally {
      await small.close()
    }
  }, 120_000)
  it('E07 reads and compares an older version, and draws a picture that counts as seen', async () => {
    const { boss } = acme,
      id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Old', in: acme.shared }))
    for (const n of [1, 2, 3]) await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[n]] }])
    expect(listIn(await boss.read(id, { place: 'Sheet1!A1', revision: 2 }), 'cells', Cells)[0]?.[0]?.value).toBe(2)
    expect(
      listIn(await boss.do('fetch', { id, what: 'comparison', since: 1 }), 'differences', Schema.Unknown),
    ).toHaveLength(1)
    const drawn = await boss.do('fetch', { id, what: 'picture' })
    expect(
      await boss.send('edit', {
        id,
        changeId: boss.changeId(),
        request: idIn(drawn, 'request'),
        seen: [idIn(drawn, 'seen')],
        baseRevision: 3,
        edits: [{ edit: 'setCells', at: 'Sheet1!A1', values: [[4]] }],
      }),
    ).toMatchObject({ status: 'done' })
  }, 60_000)
})
