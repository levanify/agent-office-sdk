import { cp, readFile, rename, rm, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { catchUp, makeBackup, restoreBackup, type Office, type OutsidePlace, type Restored } from '@office/server'
import type { Reply } from '@office/server'
import {
  agentOf,
  comesBack,
  company,
  good,
  idIn,
  joins,
  makePlace,
  openOffice,
  saying,
  toolsOfTests,
  whomOf,
  type Caller,
  type Company,
  type Place,
} from './test-office.ts'

const numbers = (n: number): readonly number[] => Array.from({ length: n }, (_, i) => i)
const here = (who: Caller | undefined): Caller => {
  if (who === undefined) throw new Error('This person does not get in')
  return who
}
describe('a backup and its restore', () => {
  let place: Place,
    first: Office,
    acme: Company,
    ben: Caller,
    eve: Caller,
    id: string,
    made: string,
    backup: string,
    home: Place,
    kept: readonly string[],
    outside: OutsidePlace,
    waits: Reply,
    addresses: readonly string[]
  const open: Office[] = [],
    befores: string[] = []
  const starts = (at: Place): Office => {
    const office = openOffice(at, { outside })
    open.push(office)
    return office
  }
  const restores = async (from = backup): Promise<Restored> => {
    const { owner, password } = home.database,
      done = await restoreBackup({
        owner,
        password,
        files: home.folder,
        outside,
        generationFile: `${place.folder}-more/generation`,
        from,
        tools: toolsOfTests(),
      })
    if (done.before !== undefined) befores.push(done.before.database)
    return done
  }
  const content = async (who: Caller): Promise<readonly string[]> =>
    (await who.lines(id)).filter((l) => !l.startsWith('during'))
  beforeAll(async () => {
    place = await makePlace()
    outside = { list: `${place.folder}-more/record/taken-away.txt`, number: `${place.folder}-more/last` }
    first = starts(place)
    acme = await company(first, 'acme')
    await catchUp(place.database.owner, outside)
    ben = await joins(first, acme, 'ben', 'editor')
    eve = await joins(first, acme, 'eve')
    id = await acme.boss.note('Plan', ['a', 'b'], acme.shared)
    made = await acme.boss.note('Only mine', ['secret'])
    good(
      await acme.boss.approve(
        await acme.boss.send('share', {
          id: made,
          change: { kind: 'give', to: whomOf(acme, 'eve'), role: 'viewer' },
          changeId: acme.boss.changeId(),
        }),
      ),
    )
    for (const n of numbers(205)) await acme.boss.edit(id, [{ edit: 'setLine', at: 'L1', to: { number: n } }])
    await first.care.run()
    kept = await acme.boss.lines(id)
    const agent = await agentOf(acme.boss)
    waits = await agent.do('share', { id: made, change: { kind: 'restrict', on: true } })
    addresses = [
      idIn(await ben.do('download', { id, format: 'office' }), 'url'),
      idIn(await ben.do('upload', { name: 'later.txt', size: 1 }), 'url'),
    ]
    const target = new URL(place.database.owner)
    target.pathname += '_home'
    home = { ...place, folder: `${place.folder}-more/files`, database: { ...place.database, owner: target.toString() } }
    backup = `${place.folder}-more/backup`
    const typing = numbers(30).map((n) =>
      ben.tryEdit(id, [{ edit: 'insertLine', after: 'start', line: { text: `during ${n}` } }]),
    )
    await makeBackup({ owner: place.database.owner, files: place.folder, to: backup, tools: toolsOfTests() })
    await Promise.all(typing)
  }, 400_000)
  afterAll(async () => {
    await Promise.all(open.map((office) => office.close()))
    for (const name of [...befores, home.database.owner.split('/').at(-1) ?? ''])
      await place.database.ask(`drop database if exists "${name}" with (force)`)
    await place.drop()
    await rm(`${place.folder}-more`, { recursive: true, force: true })
  })

  it('V10 brings the files, their history and their old versions back on an empty computer, and ends everything that was handed out', async () => {
    const waiting = acme.boss.changeId(),
      done = await restores()
    expect(done).toMatchObject({ generation: 'g2', before: undefined, accessSince: 'no database to compare with' })
    const office = starts(home),
      boss = here(await comesBack(office, acme, 'boss'))
    const [download = '', upload = ''] = addresses
    expect((await office.http.request(download)).status).toBe(404)
    expect((await office.http.request(upload, { method: 'PUT', body: 'x' })).status).toBe(404)
    expect(await boss.approve(waits)).toHaveProperty('refused')
    expect(await content(boss)).toEqual(kept)
    expect(await boss.lines(id, { revision: 150 })).toEqual(await acme.boss.lines(id, { revision: 150 }))
    expect(
      await boss.tryEdit(id, [{ edit: 'setLine', at: 'L1', to: { text: 'late' } }], { changeId: waiting }),
    ).toMatchObject({ refused: 'went_back' })
    expect(await boss.tryEdit(id, [{ edit: 'setLine', at: 'L1', to: { text: 'after' } }])).toMatchObject({
      status: 'done',
    })
    await office.close()
  }, 400_000)
  it('V10 brings no access back that was taken away since, and gives another generation each time', async () => {
    const office = starts(home),
      boss = here(await comesBack(office, acme, 'boss'))
    good(
      await boss.approve(
        await boss.do('share', { id: acme.shared, change: { kind: 'remove', from: whomOf(acme, 'ben') } }),
      ),
    )
    const asked = await boss.do('share', { id: made, change: { kind: 'remove', from: whomOf(acme, 'eve') } })
    if (asked['approvalUrl'] !== undefined) good(await boss.approve(asked))
    await expect(restores()).rejects.toMatchObject({ reason: 'in_use' })
    await office.close()
    const done = await restores()
    expect(done).toMatchObject({ generation: 'g3', accessSince: 'taken away again' })
    const again = starts(home),
      owner = here(await comesBack(again, acme, 'boss'))
    expect(await content(owner)).toEqual(kept)
    expect(await here(await comesBack(again, acme, 'ben')).send('fetch', { id, what: 'content' })).toMatchObject({
      refused: 'not_found',
    })
    expect(await here(await comesBack(again, acme, 'eve')).send('fetch', { id: made, what: 'content' })).toMatchObject({
      refused: 'not_found',
    })
    expect(await eve.lines(made)).toEqual(['secret'])
    await again.close()
    const { database = '', files = '' } = done.before ?? {},
      address = new URL(home.database.owner)
    address.pathname = `/${database}`
    const before = starts({ ...home, folder: files, database: { ...home.database, owner: address.toString() } }),
      then = here(await comesBack(before, acme, 'boss'))
    expect(await then.lines(id)).toContain('after')
    await before.close()
  }, 400_000)
  it('V10 makes no backup while a file that the database mentions is gone, names it, and makes one when it is back', async () => {
    const [{ path }] = Schema.decodeUnknownSync(
        Schema.TupleWithRest(Schema.Tuple([Schema.Struct({ path: Schema.String })]), [Schema.Unknown]),
      )(await place.database.ask('select path from snapshot order by path')),
      at = join(place.folder, path),
      to = `${place.folder}-more/later`
    const makes = () => makeBackup({ owner: place.database.owner, files: place.folder, to, tools: toolsOfTests() })
    await rename(at, `${at}-away`)
    await expect(makes()).rejects.toMatchObject({ reason: 'incomplete', message: saying(path) })
    await expect(restores(to)).rejects.toMatchObject({ reason: 'no_backup' })
    await rename(`${at}-away`, at)
    expect((await makes()).files.map((f) => f.path)).toContain(path)
  }, 400_000)
  it('V10 never puts a backup in place whose list is without a file that its database mentions', async () => {
    const thin = `${place.folder}-more/thin`,
      list = join(thin, 'backup.json')
    await cp(backup, thin, { recursive: true })
    const its = Schema.decodeUnknownSync(giving({ files: Schema.Array(giving({ path: Schema.String })) }))(
        JSON.parse(await readFile(list, 'utf8')),
      ),
      [gone, ...files] = its.files
    await writeFile(list, JSON.stringify({ ...its, files, missing: [gone?.path] }))
    await rm(join(thin, 'files', gone?.path ?? ''))
    const names = async (): Promise<unknown> =>
        place.database.ask('select datname from pg_database where starts_with(datname, $1) order by 1', [
          home.database.owner.split('/').at(-1),
        ]),
      before = await names()
    await expect(restores(thin)).rejects.toMatchObject({ reason: 'incomplete', message: saying(gone?.path ?? '') })
    expect(await names()).toEqual(before)
    const office = starts(home)
    expect(await content(here(await comesBack(office, acme, 'boss')))).toEqual(kept)
    await office.close()
  }, 400_000)
  it('V10 refuses a damaged or unfinished backup, and changes nothing', async () => {
    const damaged = `${place.folder}-more/damaged`,
      [{ path }] = Schema.decodeUnknownSync(
        Schema.TupleWithRest(Schema.Tuple([Schema.Struct({ path: Schema.String })]), [Schema.Unknown]),
      )(await place.database.ask('select path from snapshot order by path'))
    await cp(backup, damaged, { recursive: true })
    const at = join(damaged, 'files', path),
      bytes = await readFile(at)
    bytes[10] = (bytes[10] ?? 0) ^ 1
    await writeFile(at, bytes)
    await expect(restores(damaged)).rejects.toMatchObject({ reason: 'damaged' })
    await expect(restores(join(damaged, 'files'))).rejects.toMatchObject({ reason: 'no_backup' })
    await expect(
      makeBackup({ owner: place.database.owner, files: place.folder, to: backup, tools: toolsOfTests() }),
    ).rejects.toMatchObject({ reason: 'not_empty' })
    const office = starts(home)
    expect(await content(here(await comesBack(office, acme, 'boss')))).toEqual(kept)
    await office.close()
  }, 400_000)
})
