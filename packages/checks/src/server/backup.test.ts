import { cp, readdir, readFile, rm, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { makeBackup, restoreBackup, type Office, type Restored } from '@office/server'
import { agentOf, comesBack, company, emailOf, good, joins, makePlace, openOffice, type Caller, type Company, type Place } from './test-office.ts'

const numbers = (n: number): readonly number[] => Array.from({ length: n }, (_, i) => i)
const here = (who: Caller | undefined): Caller => { if (who === undefined) throw new Error('This person does not get in'); return who }
describe('a backup and its restore', () => {
  let place: Place, first: Office, acme: Company, ben: Caller, eve: Caller, id: string, made: string, backup: string, home: Place, kept: readonly string[]
  const open: Office[] = [], befores: string[] = []
  const starts = (at: Place): Office => { const office = openOffice(at); open.push(office); return office }
  const restores = async (from = backup): Promise<Restored> => {
    const { owner, password } = home.database, done = await restoreBackup({ owner, password, files: home.folder, generationFile: `${place.folder}-more/generation`, from })
    if (done.before !== undefined) befores.push(done.before.database)
    return done
  }
  const content = async (who: Caller): Promise<readonly string[]> => (await who.lines(id)).filter((l) => !l.startsWith('during'))
  beforeAll(async () => {
    place = await makePlace()
    first = starts(place)
    acme = await company(first, 'acme')
    ben = await joins(first, acme, 'ben', 'editor')
    eve = await joins(first, acme, 'eve')
    id = await acme.boss.note('Plan', ['a', 'b'], acme.shared)
    made = await acme.boss.note('Only mine', ['secret'])
    good(await acme.boss.approve(await acme.boss.send('share', { id: made, change: { kind: 'give', to: emailOf(acme, 'eve'), role: 'viewer' }, changeId: acme.boss.changeId() })))
    for (const n of numbers(205)) await acme.boss.edit(id, [{ edit: 'setLine', at: 'L1', to: { number: n } }])
    await first.care.run()
    kept = await acme.boss.lines(id)
    const target = new URL(place.database.owner)
    target.pathname += '_home'
    home = { ...place, folder: `${place.folder}-more/files`, database: { ...place.database, owner: target.toString() } }
    backup = `${place.folder}-more/backup`
    const typing = numbers(30).map((n) => ben.tryEdit(id, [{ edit: 'insertLine', after: 'start', line: { text: `during ${n}` } }]))
    await makeBackup({ owner: place.database.owner, files: place.folder, to: backup })
    await Promise.all(typing)
  }, 60_000)
  afterAll(async () => {
    await Promise.all(open.map((office) => office.close()))
    for (const name of [...befores, home.database.owner.split('/').at(-1) ?? '']) await place.database.ask(`drop database if exists "${name}" with (force)`)
    await place.drop()
    await rm(`${place.folder}-more`, { recursive: true, force: true })
  })

  it('V10 brings the files, their history and their old versions back on an empty computer, and ends everything that was handed out', async () => {
    const agent = await agentOf(acme.boss), waiting = acme.boss.changeId(), done = await restores()
    expect(done).toMatchObject({ generation: 'g2', missing: [], before: undefined, accessSince: 'no database to compare with', withoutAdministrator: [] })
    const office = starts(home), boss = here(await comesBack(office, acme, 'boss', 'acme'))
    for (const old of [acme.boss, ben, agent]) expect(await old.on(office).send('fetch', { id, what: 'content' })).toMatchObject({ refused: 'no_session' })
    expect(await content(boss)).toEqual(kept)
    expect(await boss.lines(id, { revision: 150 })).toEqual(await acme.boss.lines(id, { revision: 150 }))
    expect(await boss.tryEdit(id, [{ edit: 'setLine', at: 'L1', to: { text: 'late' } }], { changeId: waiting })).toMatchObject({ refused: 'went_back' })
    expect(await boss.tryEdit(id, [{ edit: 'setLine', at: 'L1', to: { text: 'after' } }])).toMatchObject({ status: 'done' })
    await office.close()
  }, 60_000)
  it('V10 brings nobody back who has left or lost access since, and gives another generation each time', async () => {
    const office = starts(home), boss = here(await comesBack(office, acme, 'boss', 'acme'))
    good(await office.settings.removePerson(boss.key, (await office.settings.me(here(await comesBack(office, acme, 'ben')).key).then(good)).person.id))
    const asked = await boss.do('share', { id: made, change: { kind: 'remove', from: emailOf(acme, 'eve') } })
    if (asked['approvalUrl'] !== undefined) good(await boss.approve(asked))
    await expect(restores()).rejects.toMatchObject({ reason: 'in_use' })
    await office.close()
    const done = await restores()
    expect(done).toMatchObject({ generation: 'g3', accessSince: 'taken away again', withoutAdministrator: [] })
    const again = starts(home), owner = here(await comesBack(again, acme, 'boss', 'acme'))
    expect(await content(owner)).toEqual(kept)
    expect(await comesBack(again, acme, 'ben')).toBeUndefined()
    expect(await here(await comesBack(again, acme, 'eve')).send('fetch', { id: made, what: 'content' })).toMatchObject({ refused: 'not_found' })
    expect(await eve.lines(made)).toEqual(['secret'])
    await again.close()
    const { database = '', files = '' } = done.before ?? {}, address = new URL(home.database.owner)
    address.pathname = `/${database}`
    const before = starts({ ...home, folder: files, database: { ...home.database, owner: address.toString() } }), then = here(await comesBack(before, acme, 'boss', 'acme'))
    expect(await then.lines(id)).toContain('after')
    await before.close()
  }, 60_000)
  it('V10 refuses a damaged or unfinished backup, and changes nothing', async () => {
    const damaged = `${place.folder}-more/damaged`, names = (await readdir(join(backup, 'files'), { recursive: true, withFileTypes: true })).filter((e) => e.isFile())
    await cp(backup, damaged, { recursive: true })
    const one = names[0], at = join(one?.parentPath ?? '', one?.name ?? '').replace(backup, damaged), bytes = await readFile(at)
    bytes[10] = (bytes[10] ?? 0) ^ 1
    await writeFile(at, bytes)
    await expect(restores(damaged)).rejects.toMatchObject({ reason: 'damaged' })
    await expect(restores(join(damaged, 'files'))).rejects.toMatchObject({ reason: 'no_backup' })
    await expect(makeBackup({ owner: place.database.owner, files: place.folder, to: backup })).rejects.toMatchObject({ reason: 'not_empty' })
    const office = starts(home)
    expect(await content(here(await comesBack(office, acme, 'boss', 'acme')))).toEqual(kept)
    await office.close()
  }, 60_000)
})
