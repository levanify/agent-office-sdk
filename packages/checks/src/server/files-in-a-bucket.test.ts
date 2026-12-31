import { join } from 'node:path'
import { stat } from 'node:fs/promises'
import {
  CannotStart,
  filesInBucket,
  openBucket,
  outsideListIn,
  promisesAt,
  writeDown,
  type OutsidePlace,
} from '@office/server'
import { afterAll, beforeAll, beforeEach, describe, expect, it } from 'vitest'
import { BucketRefused, mayPass } from '../../../server/src/store/db/trouble.ts'
import { bucketService, type BucketService } from './bucket-service.ts'
import { company, good, joins, makePlace, matching, saying, startAt, whomOf, type Place } from './test-office.ts'

const later = (): Date => new Date(Date.now() + 60_000)
const bytes = Uint8Array.of(0, 127, 255)

describe('files in a bucket', () => {
  let service: BucketService
  beforeEach(() => {
    service = bucketService()
    return () => service.stop()
  })
  const store = () => filesInBucket(openBucket(service.at))
  const taken = (organisation: string, what: 'grant' | 'deleted' = 'grant') => ({
    what,
    organisation,
    about: 'a_1',
    whose: null,
    role: null,
    at: '2027-01-10T00:00:00.000Z',
  })

  it('V02 keeps, lists and removes the files of one organisation, over more than one page, and never those of another [cap:WORK-H1]', async () => {
    const files = store(),
      own = await Promise.all(Array.from({ length: 7 }, () => files.put('auth0|org:1', 'exports', bytes))),
      other = await files.put('auth0|org:12', 'exports', bytes)
    expect(await files.get('auth0|org:1', own[0] ?? '')).toEqual(bytes)
    expect((await Array.fromAsync(files.writtenBefore('auth0|org:1', later()))).toSorted()).toEqual(own.toSorted())
    expect(await Array.fromAsync(files.writtenBefore('auth0|org:1', new Date(0)))).toEqual([])
    for (const path of [other, 'auth0|org:1', 'auth0|org:1/../auth0|org:12/x', 'auth0|org:1/./x']) {
      await expect(async () => files.get('auth0|org:1', path)).rejects.toBeInstanceOf(Error)
      await expect(async () => files.remove('auth0|org:1', path)).rejects.toBeInstanceOf(Error)
    }
    await expect(async () => files.removeAll('..')).rejects.toBeInstanceOf(Error)
    await files.remove('auth0|org:1', own[0] ?? '')
    await files.remove('auth0|org:1', own[0] ?? '')
    await expect(files.get('auth0|org:1', own[0] ?? '')).rejects.toBeInstanceOf(Error)
    await files.removeAll('auth0|org:1')
    expect(service.has()).toEqual([`files/${other}`])
  })
  it('V02 tries again when the bucket is busy or does not answer, and says at once when it refuses', async () => {
    const files = store()
    service.fails(503, 503)
    const path = await files.put('org', 'a_1', bytes)
    expect(service.takesAsked()).toHaveLength(3)
    expect(await files.get('org', path)).toEqual(bytes)
    service.takesAsked()
    service.fails(403)
    await expect(files.put('org', 'a_1', bytes)).rejects.toSatisfy(
      (error) => error instanceof BucketRefused && !mayPass(error),
    )
    expect(service.takesAsked()).toHaveLength(1)
    expect(service.has()).toEqual([`files/${path}`])
    await service.stop()
    await expect(files.get('org', path)).rejects.toSatisfy((error) => error instanceof BucketRefused && mayPass(error))
  })
  it('P03 keeps the record of what was taken away in order, reads only what is new, and says when a part is missing', async () => {
    const bucket = openBucket(service.at),
      place: OutsidePlace = { bucket, list: 'record/taken-away/', number: 'last-taken-away' },
      list = outsideListIn(place),
      nobody = { number: 0, print: '' }
    expect((await list.since(nobody)).doubts).toEqual(['no list'])
    const first = await list.add([taken('one', 'deleted')], nobody)
    let known = first
    for (const name of ['two', 'three', 'four', 'five', 'six']) known = await list.add([taken(name)], known)
    expect(known.number).toBe(7)
    service.takesAsked()
    expect(await list.add([], known)).toEqual(known)
    expect(await list.since(known)).toMatchObject({ entries: [], doubts: [] })
    expect(service.takesAsked().filter((one) => one.startsWith('GET record/'))).toHaveLength(2)
    const since = await list.since(first)
    expect(since.entries.map((e) => e.organisation)).toEqual(['two', 'three', 'four', 'five', 'six'])
    expect(since).toMatchObject({ doubts: [], last: { number: 7 } })
    service.takesAsked()
    expect(await list.lastOfEach()).toMatchObject([{ what: 'deleted', organisation: 'one' }])
    expect(service.takesAsked().filter((one) => one.startsWith('GET record/'))).toHaveLength(1)
    const keys = service.has().filter((key) => key.startsWith('record/')),
      bringsBack = service.loses(keys[3] ?? '')
    expect((await list.since(first)).doubts).toEqual(['a gap'])
    bringsBack()
    service.loses(keys.at(-1) ?? '')
    expect((await list.since(first)).doubts).toEqual(['no end'])
    expect((await list.since(known)).doubts).toContain('another list')
    expect(await list.add([taken('seven')], known)).toMatchObject({ number: 9 })
    expect((await list.since(first)).doubts).toEqual(['a gap'])
  })
  it('P03 loses no line when a server that had lost the database writes late with a number that was used again', async () => {
    const list = outsideListIn({ bucket: openBucket(service.at), list: 'record/taken-away/', number: 'last' }),
      known = await list.add([taken('one')], { number: 0, print: '' })
    await Promise.all([list.add([taken('late')], known), list.add([taken('new')], known)])
    const names = (await list.since(known)).entries.map((e) => e.organisation)
    expect(names.toSorted()).toEqual(['late', 'new'])
  })
})

describe('a server whose disk is lost at every restart', () => {
  let place: Place, service: BucketService
  beforeAll(async () => {
    place = await makePlace()
    service = bucketService()
  }, 60_000)
  afterAll(async () => {
    await service.stop()
    await place.drop()
  })
  const starts = async (tell: (line: string) => void = () => undefined) => {
    const { office } = await startAt(place, {
      files: service.at,
      address: 'http://localhost:4100',
      port: 0,
      tell,
    })
    return office
  }

  it('P03 V02 has every file after a restart, and takes access away again when the database was brought back to an earlier day [cap:WORK-H1]', async () => {
    const { ask } = place.database,
      first = await starts(),
      acme = await company(first, 'acme'),
      ben = await joins(first, acme, 'ben', 'viewer'),
      id = (await acme.boss.do('create', { type: 'spreadsheet', title: 'Plan', in: acme.shared }))['id'],
      grants = await ask('select row_to_json(g)::text as row from "grant" g'),
      [before] = await ask('select outside_number as number, outside_print as print from installation')
    expect(good(await ben.send('fetch', { id }))).toMatchObject({ id })
    good(
      await acme.boss.approve(
        await acme.boss.do('share', { id: acme.shared, change: { kind: 'remove', from: whomOf(acme, 'ben') } }),
      ),
    )
    expect(await ben.send('fetch', { id })).toMatchObject({ refused: 'not_found' })
    await first.close()
    expect(service.has()).toEqual(
      expect.arrayContaining([matching(/^files\/.+\/a_/), matching(/^record\/taken-away\/0+\d+-/), 'last-taken-away']),
    )
    for (const { row } of grants)
      await ask(
        'insert into "grant" select * from json_populate_record(null::"grant", $1::text::json) on conflict do nothing',
        [row],
      )
    await ask('update installation set outside_number = $1, outside_print = $2', [
      before?.['number'],
      before?.['print'],
    ])
    const told: string[] = [],
      second = await starts((line) => told.push(line))
    try {
      expect(told).toEqual(expect.arrayContaining([saying('taken away again (1 changes)')]))
      expect(await ben.on(second).send('fetch', { id })).toMatchObject({ refused: 'not_found' })
      expect(await acme.boss.on(second).read(String(id))).toMatchObject({ id })
    } finally {
      await second.close()
    }
    const calm: string[] = []
    await (await starts((line) => calm.push(line))).close()
    expect(calm.filter((line) => line.includes('record'))).toEqual([])
    await expect(stat(join(`${place.folder}-record`))).rejects.toMatchObject({ code: 'ENOENT' })
  }, 120_000)
  it('C01 V02 remembers in the bucket what was announced to customers', async () => {
    const where = { owner: place.database.owner, beside: 'record/announced.txt', bucket: openBucket(service.at) },
      list = { announced: {}, able: {} }
    await writeDown(where, new Map([['x one', '2027-01-10']]))
    await writeDown(where, new Map([['x two', '2027-01-11']]))
    await place.database.ask("delete from announced where name like 'x %'")
    const names = [...(await promisesAt(where, list)).keys()].filter((name) => name.startsWith('x '))
    expect(names).toEqual(['x one', 'x two'])
  })
  it('V01 V02 says what is wrong with the bucket, and starts nothing', async () => {
    const wrong = startAt(place, {
      files: { ...service.at, accessKeyId: 'another', secretAccessKey: 'a-secret-word' },
      address: 'http://localhost:4100',
      port: 0,
    })
    await expect(wrong).rejects.toBeInstanceOf(CannotStart)
    await expect(wrong).rejects.toMatchObject({ message: saying('403 InvalidAccessKeyId') })
    await expect(wrong).rejects.not.toMatchObject({ message: saying('a-secret-word') })
  })
})
