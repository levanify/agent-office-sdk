import { mkdir, mkdtemp, readFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import {
  atRelease,
  lackingIn,
  takenOff,
  writeDown,
  type Announced,
  type PromisePlace,
  type Started,
} from '@office/server'
import { Browser } from '../server/browser.ts'
import { makePlace, startAt, type Place } from '../server/test-office.ts'
import { contractNow, namesNow } from './contract-now.ts'

const nothing: Announced = { announced: {}, able: {} }
describe('the list of what was announced', () => {
  it('C01 announces everything with the first release, and something new one release after the server can do it', () => {
    const first = atRelease(nothing, ['a', 'b'], '2027-01-10'),
      second = atRelease(first, ['a', 'b', 'c'], '2027-02-10'),
      third = atRelease(second, ['a', 'b', 'c', 'd'], '2027-03-10')
    expect(first).toEqual({ announced: { a: '2027-01-10', b: '2027-01-10' }, able: {} })
    expect(second).toEqual({ announced: { a: '2027-01-10', b: '2027-01-10' }, able: { c: '2027-02-10' } })
    expect(atRelease(second, ['a', 'b', 'c'], '2027-02-10')).toEqual(second)
    expect(third).toEqual({
      announced: { a: '2027-01-10', b: '2027-01-10', c: '2027-03-10' },
      able: { d: '2027-03-10' },
    })
    expect(atRelease(third, ['a', 'b', 'c'], '2027-04-10').able).toEqual({})
  })
  it('C01 notices a name that is taken off the list, that has another day, or that this version cannot do', () => {
    const was: Announced = { announced: { a: '2027-01-10', b: '2027-01-10' }, able: {} }
    expect(takenOff(was, { announced: { a: '2027-01-11', c: '2027-01-11' }, able: {} })).toEqual(['a', 'b'])
    expect(takenOff(was, atRelease(was, ['a', 'b', 'c'], '2027-02-10'))).toEqual([])
    expect(lackingIn(Object.keys(was.announced), ['a'])).toEqual(['b'])
  })
})
describe('a server and what was announced', () => {
  let place: Place, where: PromisePlace, names: readonly string[], started: Started | undefined
  const record = (): string => `${place.folder}-record`
  const starts = async (announced: Announced): Promise<Started> => {
    const its = await startAt(place, {
      address: 'http://127.0.0.1:1',
      port: 0,
      record: record(),
      announced,
      tell: () => undefined,
      report: () => undefined,
    })
    started = its
    return its
  }
  const editsSaid = async ({ office }: Started): Promise<string> => {
    const { port, close } = await office.listen({ port: 0 }),
      page = await new Browser(`http://127.0.0.1:${port}`).get('/v1/description')
    await close()
    return page.text
  }
  beforeAll(async () => {
    place = await makePlace()
    await mkdir(record(), { recursive: true })
    where = { owner: place.database.owner, beside: join(record(), 'announced.txt') }
    names = namesNow(await contractNow())
  }, 300_000)
  afterAll(async () => {
    await started?.office.close()
    await rm(record(), { recursive: true, force: true })
    await place.drop()
  })

  it('C01 does not mention an edit that is not announced yet, and goes on to offer it after the release went back', async () => {
    const later = 'edit spreadsheet setCells',
      old: Announced = {
        announced: Object.fromEntries(names.filter((n) => !n.startsWith(later)).map((n) => [n, '2027-01-10'])),
        able: { [later]: '2027-01-10' },
      }
    const before = await starts(old)
    expect(await editsSaid(before)).not.toContain('"setCells"')
    await before.office.close()
    const newer = await starts(atRelease(old, names, '2027-02-10'))
    expect(await editsSaid(newer)).toContain('"setCells"')
    await newer.office.close()
    const back = await starts(old)
    expect(await editsSaid(back)).toContain('"setCells"')
    await back.office.close()
  }, 300_000)
  it('C01 does not start when this version lacks something that was announced, and also knows it after the database was brought back', async () => {
    await writeDown(where, new Map([['edit spreadsheet drawByHand', '2027-03-10']]))
    await expect(starts(nothing)).rejects.toMatchObject({ cause: ['edit spreadsheet drawByHand'] })
    await place.database.ask('delete from announced')
    expect(await readFile(where.beside, 'utf8')).toContain('2027-03-10\tedit spreadsheet drawByHand')
    await expect(starts(nothing)).rejects.toMatchObject({ cause: ['edit spreadsheet drawByHand'] })
  }, 300_000)
  it('C01 writes down in the database and beside it what it announces, once', async () => {
    const folder = await mkdtemp(join(tmpdir(), 'office-')),
      beside = join(folder, 'announced.txt'),
      all = new Map([
        ['x one', '2027-01-10'],
        ['x two', '2027-01-10'],
      ])
    await writeDown({ owner: place.database.owner, beside }, all)
    await writeDown({ owner: place.database.owner, beside }, all)
    expect(await readFile(beside, 'utf8')).toBe('2027-01-10\tx one\n2027-01-10\tx two\n')
    expect(await place.database.ask("select name from announced where name like 'x %' order by name")).toEqual([
      { name: 'x one' },
      { name: 'x two' },
    ])
    await rm(folder, { recursive: true, force: true })
  })
})
