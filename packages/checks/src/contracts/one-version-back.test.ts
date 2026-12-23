import { mkdir, readFile, rm } from 'node:fs/promises'
import { join } from 'node:path'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Announced, atRelease, mustKeep, promisesAt, startServer, type PromisePlace } from '@office/server'
import { makePlace, type Place } from '../server/test-office.ts'
import { contractNow, namesNow } from './contract-now.ts'

const added = 'edit spreadsheet setCells',
  older = 'edit spreadsheet deleteRows'

describe('going back to the version before', () => {
  let place: Place, where: PromisePlace, names: readonly string[], before: Announced, beta: Announced
  const isAdded = (name: string): boolean => name === added || name.startsWith(added + ' ')
  const runsOnce = async (announced: Announced): Promise<void> => {
    const { office } = await startServer({
      address: 'http://127.0.0.1:1',
      port: 0,
      database: { owner: place.database.owner, password: place.database.password },
      files: place.folder,
      record: place.folder + '-record',
      announced,
      tell: () => undefined,
      report: () => undefined,
    })
    await office.close()
  }
  const startsWith = async (list: Announced, able: readonly string[]): Promise<void> => {
    mustKeep(await promisesAt(where, list), able)
  }
  const versionBefore = (): Promise<void> =>
    startsWith(
      before,
      names.filter((name) => !isAdded(name)),
    )

  beforeAll(async () => {
    place = await makePlace()
    await mkdir(place.folder + '-record', { recursive: true })
    where = { owner: place.database.owner, beside: join(place.folder + '-record', 'announced.txt') }
    names = namesNow(await contractNow())
    before = {
      announced: Object.fromEntries(names.filter((name) => !isAdded(name)).map((name) => [name, '2027-01-10'])),
      able: {},
    }
    beta = Announced.parse({
      announced: {
        ...before.announced,
        ...Object.fromEntries(names.filter(isAdded).map((name) => [name, '2027-02-10'])),
      },
      able: {},
      early: '2027-02-10',
    })
  }, 300_000)
  afterAll(async () => {
    await rm(place.folder + '-record', { recursive: true, force: true })
    await place.drop()
  })

  it('C01 the version before starts after a version that announced something in the release that brought it [cap:WORK-H5]', async () => {
    await runsOnce(before)
    await runsOnce(beta)
    await expect(versionBefore()).resolves.toBeUndefined()
  }, 300_000)

  it('C01 a version that lacks an older name is still refused, and so is one that lacks a name of its own [cap:WORK-H5]', async () => {
    await runsOnce(beta)
    const withoutOlder = names.filter((name) => !isAdded(name) && name !== older)
    await expect(startsWith({ announced: {}, able: {} }, withoutOlder)).rejects.toMatchObject({ cause: [older] })
    await expect(
      startsWith(
        beta,
        names.filter((name) => name !== added),
      ),
    ).rejects.toMatchObject({ cause: [added] })
  }, 300_000)

  it('C01 the next release writes the name down, and then it stays in both places [cap:WORK-H5]', async () => {
    const next = atRelease(beta, names, '2027-03-10'),
      line = '2027-02-10\t' + added + '\n'
    await runsOnce(next)
    await expect(versionBefore()).rejects.toThrow('announced to customers already: ' + added)
    await runsOnce(beta)
    await place.database.ask('delete from announced')
    await runsOnce(beta)
    expect(await readFile(where.beside, 'utf8')).toContain(line)
    expect(await place.database.ask("select announced_on from announced where name = '" + added + "'")).toEqual([
      { announced_on: '2027-02-10' },
    ])
  }, 300_000)
})
