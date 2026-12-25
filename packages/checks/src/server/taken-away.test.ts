import { cp, mkdir, readFile, rm, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import {
  catchUp,
  makeBackup,
  recordOf,
  restoreBackup,
  type Office,
  type RecordPlace,
  type Restored,
} from '@office/server'
import {
  comesBack,
  company,
  whomOf,
  good,
  joins,
  makePlace,
  matching,
  openOffice,
  saying,
  toolsOfTests,
  type Company,
  type Place,
} from './test-office.ts'

describe('what was taken away since a backup', () => {
  let place: Place,
    first: Office,
    acme: Company,
    more: string,
    record: RecordPlace,
    shared: string,
    binned: string,
    turn = 0
  const open: Office[] = [],
    homes: Place[] = []
  const starts = (at: Place, its = record): Office => {
    const office = openOffice(at, { outside: its.outside })
    open.push(office)
    return office
  }
  const emptyComputer = (): Place => {
    const owner = new URL(place.database.owner)
    owner.pathname += `_home${++turn}`
    const home = {
      ...place,
      folder: join(more, `home${turn}`),
      database: { ...place.database, owner: owner.toString() },
    }
    homes.push(home)
    return home
  }
  const restores = (
    home: Place,
    its: RecordPlace = record,
    wishes: { readonly openWithoutKnowing?: boolean; readonly keepAccessOfBackup?: boolean } = {},
  ): Promise<Restored> =>
    restoreBackup({
      owner: home.database.owner,
      password: home.database.password,
      files: home.folder,
      outside: its.outside,
      generationFile: its.generationFile,
      from: join(more, 'backup'),
      tools: toolsOfTests(),
      ...wishes,
    })
  const shares = async (id: string, change: Readonly<Record<string, unknown>>): Promise<void> => {
    const asked = await acme.boss.do('share', { id, change })
    if (asked['approvalUrl'] !== undefined) good(await acme.boss.approve(asked))
  }
  const copied = async (change: (its: RecordPlace) => Promise<unknown>): Promise<RecordPlace> => {
    const files = join(more, `changed${++turn}`),
      its = recordOf({ files })
    await mkdir(files, { recursive: true })
    await cp(record.folder, its.folder, { recursive: true })
    await cp(record.outside.number, its.outside.number)
    await change(its)
    return its
  }
  const sees = async (office: Office, name: string, id: string): Promise<unknown> =>
    (await comesBack(office, acme, name))?.send('fetch', { id, what: 'content' })
  beforeAll(async () => {
    place = await makePlace()
    more = `${place.folder}-more`
    await mkdir(more)
    record = recordOf({ files: place.folder, record: join(more, 'record') })
    await catchUp(place.database.owner, record.outside)
    first = starts(place)
    acme = await company(first, 'acme')
    await joins(first, acme, 'ben', 'editor')
    await joins(first, acme, 'eve')
    await joins(first, acme, 'dan', 'editor')
    shared = await acme.boss.note('Salaries of Quetzalcoatl', ['a', 'b'], acme.shared)
    binned = await acme.boss.note('Delete me for good', ['secret'], acme.shared)
    await shares(shared, { kind: 'give', to: whomOf(acme, 'eve'), role: 'viewer' })
    await first.care.run()
    await makeBackup({
      owner: place.database.owner,
      files: place.folder,
      to: join(more, 'backup'),
      tools: toolsOfTests(),
    })
    await shares(acme.shared, { kind: 'remove', from: whomOf(acme, 'ben') })
    await shares(shared, { kind: 'remove', from: whomOf(acme, 'eve') })
    await shares(acme.shared, { kind: 'give', to: whomOf(acme, 'dan'), role: 'viewer' })
    const goes = await acme.boss.do('delete', { id: binned })
    if (goes['approvalUrl'] !== undefined) good(await acme.boss.approve(goes))
    await place.database.ask("update artifact set gone_at = gone_at - interval '31 days' where id = $1", [binned])
    await first.care.clean()
    expect(await place.database.ask('select id from artifact where id = $1', [binned])).toEqual([])
    await first.close()
  }, 400_000)
  afterAll(async () => {
    await Promise.all(open.map((office) => office.close()))
    for (const home of homes)
      await place.database.ask(
        `drop database if exists "${new URL(home.database.owner).pathname.slice(1)}" with (force)`,
      )
    await place.drop()
    await rm(more, { recursive: true, force: true })
  })

  it('V10 stays taken away on an empty computer: who lost a role or a file, and a file that was deleted for good', async () => {
    const home = emptyComputer(),
      done = await restores(home)
    expect(done).toMatchObject({ before: undefined, notKnown: [], filesDeletedAgain: 1 })
    expect(done.takenAgain).toBeGreaterThanOrEqual(3)
    const office = starts(home),
      boss = await comesBack(office, acme, 'boss')
    expect(await boss?.lines(shared)).toEqual(['a', 'b'])
    expect(await boss?.send('fetch', { id: binned, what: 'content' })).toMatchObject({ refused: 'not_found' })
    expect(await sees(office, 'ben', shared)).toMatchObject({ refused: 'not_found' })
    expect(await sees(office, 'eve', shared)).toMatchObject({ refused: 'not_found' })
    expect(
      await (await comesBack(office, acme, 'dan'))?.tryEdit(shared, [{ edit: 'setLine', at: 'L1', to: { text: 'x' } }]),
    ).toMatchObject({ refused: 'not_allowed' })
    await office.close()
    expect((await catchUp(home.database.owner, record.outside)).doubts).toEqual([])
  }, 400_000)
  it('V10 says what it cannot know when the record is missing, cut off, changed or of somebody else, and opens only after a clear yes', async () => {
    const none = recordOf({ files: join(more, 'none') }),
      home = emptyComputer()
    await expect(restores(home, none)).rejects.toMatchObject({
      reason: 'not_known',
      message: matching(/There is no record.*Nothing was changed.*whoever lost access since .* can get in again/s),
    })
    const lines = (await readFile(record.outside.list, 'utf8')).trimEnd().split('\n'),
      write = (kept: readonly string[]) => (its: RecordPlace) => writeFile(its.outside.list, `${kept.join('\n')}\n`)
    expect(lines.length).toBeGreaterThan(4)
    const cases = [
      [write(lines.slice(0, -1)), 'missing its end'],
      [write([...lines.slice(0, -2), ...lines.slice(-1)]), 'has a gap'],
      [
        write(lines.map((l, i) => (i === lines.length - 2 ? l.replace('"organisation":"o', '"organisation":"x') : l))),
        'has a gap',
      ],
      [write([]), 'There is no record'],
      [write(lines.slice(1)), 'does not continue'],
      [(its: RecordPlace) => rm(its.outside.number), 'nobody can tell if later entries are missing'],
    ] as const
    for (const [change, says] of cases)
      await expect(restores(home, await copied(change))).rejects.toMatchObject({
        reason: 'not_known',
        message: saying(says),
      })
    expect(await restores(home, none, { openWithoutKnowing: true })).toMatchObject({
      notKnown: [saying('There is no record')],
      filesDeletedAgain: 0,
    })
    const office = starts(home, none)
    expect(await sees(office, 'ben', shared)).not.toHaveProperty('refused')
    await office.close()
  }, 400_000)
  it('V10 gives back everything as it was only to somebody who asks for exactly that', async () => {
    const home = emptyComputer()
    expect(await restores(home, record, { keepAccessOfBackup: true })).toMatchObject({
      accessSince: 'not looked at',
      takenAgain: 0,
      filesDeletedAgain: 0,
    })
    await catchUp(home.database.owner, record.outside)
    const office = starts(home)
    expect(await (await comesBack(office, acme, 'ben'))?.lines(binned)).toEqual(['secret'])
    await office.close()
  }, 400_000)
  it('V10 notices when somebody put an older database in place without our command, and takes everything away again before it opens', async () => {
    const home = emptyComputer(),
      its = await copied(() => Promise.resolve()),
      old = await copied((copy) => writeFile(copy.outside.list, ''))
    await restores(home, old, { openWithoutKnowing: true })
    await rm(old.folder, { recursive: true })
    expect(await catchUp(home.database.owner, its.outside)).toMatchObject({ again: { files: 1 }, doubts: [] })
    const office = starts(home, its)
    expect(await sees(office, 'ben', shared)).toMatchObject({ refused: 'not_found' })
    await office.close()
  }, 400_000)
  it('V10 is written outside first: while that does not work, nobody is told that it was done, and it was not', async () => {
    const home = emptyComputer(),
      its = await copied(async (copy) => {
        await rm(copy.outside.list)
        await mkdir(copy.outside.list)
      })
    await restores(home, record, { keepAccessOfBackup: true })
    const office = starts(home, its),
      boss = await comesBack(office, acme, 'boss'),
      takes = async (): Promise<unknown> =>
        boss?.approve(
          await boss.do('share', { id: acme.shared, change: { kind: 'remove', from: whomOf(acme, 'dan') } }),
        )
    await expect(takes()).rejects.toThrow()
    expect(await sees(office, 'dan', shared)).not.toHaveProperty('refused')
    await rm(its.outside.list, { recursive: true })
    await cp(record.outside.list, its.outside.list)
    expect(await takes()).toMatchObject({ status: 'done' })
    expect(await sees(office, 'dan', shared)).toMatchObject({ refused: 'not_found' })
    expect(await readFile(its.outside.list, 'utf8')).toContain(
      `"what":"grant","organisation":"${acme.id}","about":"${acme.shared}"`,
    )
    await office.close()
  }, 400_000)
  it('V10 holds IDs and times, and no names, addresses, titles or content', async () => {
    const text = await readFile(record.outside.list, 'utf8')
    for (const word of ['Quetzalcoatl', 'Delete me', 'secret', 'acme', 'ben', '@', 'Shared'])
      expect(text).not.toContain(word)
    expect(Buffer.byteLength(text) / text.trimEnd().split('\n').length).toBeLessThan(500)
  })
})
