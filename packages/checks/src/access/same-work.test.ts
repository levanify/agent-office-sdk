import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest'
import { isRefusal, type ActionName } from '@office/core'
import { joinedTypes, type Office } from '@office/server'
import { company, idIn, joins, makePlace, openOffice, type Caller, type Company, type Place } from '../server/test-office.ts'
import { goesLive } from '../server/live-person.ts'
import { fontFolder } from './office-with-real-files.ts'
import { tellsItsWork, watchedWire, type Asked, type Step, type WatchedWire } from './watched-work.ts'

const counted = (all: readonly Asked[]): ReadonlyMap<string, Step> => {
  const sums = new Map<string, Step>()
  for (const { text, steps } of all) steps.forEach(({ does, times, rows }, k) => { const name = `${text.slice(0, 160)} | ${k} ${does}`, before = sums.get(name); sums.set(name, { does, times: times + (before?.times ?? 0), rows: rows + (before?.rows ?? 0) }) })
  return sums
}
const unlike = (one: readonly Asked[], two: readonly Asked[]): readonly string[] => {
  const [a, b] = [counted(one), counted(two)]
  return [...new Set([...a.keys(), ...b.keys()])].flatMap((name) => {
    const [x, y] = [a.get(name), b.get(name)]
    return x?.times === y?.times && Math.abs((x?.rows ?? 0) - (y?.rows ?? 0)) <= (x?.times ?? 0) ? [] : [`${name}: ${x?.times ?? 0}x${x?.rows ?? 0} and ${y?.times ?? 0}x${y?.rows ?? 0}`]
  })
}
describe('what the database does for a hidden file and for none', () => {
  let place: Place, office: Office, wire: WatchedWire, acme: Company, ann: Caller, hidden: string, elsewhere: string, change: string
  const folders: string[] = [], nothing = `a_${'0'.repeat(22)}`
  beforeAll(async () => {
    place = await makePlace()
    for (const setting of tellsItsWork(new URL(place.database.owner).pathname.slice(1))) await place.database.ask(setting)
    wire = await watchedWire(place.database.owner)
    office = openOffice({ ...place, database: { ...place.database, owner: wire.owner } }, { types: await joinedTypes(fontFolder) })
    acme = await company(office, 'acme'); ann = await joins(office, acme, 'ann', 'editor')
    const { boss } = acme, sheet = async (title: string, where: string): Promise<string> => idIn(await boss.do('create', { type: 'spreadsheet', title, in: where }))
    for (const name of ['With', 'Without']) { const its = idIn(await boss.do('create', { type: 'folder', title: name, in: acme.shared })); folders.push(its); for (let n = 0; n < 8; n++) await sheet(`Open ${name} ${n}`, its) }
    const [first = ''] = folders
    hidden = await sheet('Secret one', first); elsewhere = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Secret two' }))
    change = idIn(await boss.edit(hidden, [{ edit: 'setCells', at: 'Sheet1!A1', values: [['Quokka', 5]] }]), 'change')
    await place.database.ask('update artifact set restricted = true where id = $1', [hidden])
    for (const id of [hidden, elsewhere]) await place.database.ask(`insert into search_entry (organisation_id, artifact_id, place, shown_at, title, text, role, print) select $1, $2, 'p' || n, 'Sheet1!A' || n, '', 'quokka number ' || n, 1, 'x' from generate_series(1, 2000) n`, [acme.id, id])
    await vi.waitFor(async () => { expect(await place.database.ask('select id from job')).toEqual([]) }, { timeout: 120_000, interval: 200 })
    await place.database.ask('analyze')
  }, 600_000)
  afterAll(async () => { await office.close(); await wire.close(); await place.drop() })

  const asks = async (name: ActionName, input: Readonly<Record<string, unknown>>): Promise<readonly Asked[]> => {
    const go = () => ann.send(name, name === 'undo' ? { ...input, changeId: ann.changeId() } : input)
    await go(); await go()
    const { gave, asked } = await wire.during(go)
    expect([name, JSON.stringify(gave).slice(0, 200), asked.length > 0]).toEqual([name, JSON.stringify(gave).slice(0, 200), true])
    if (name !== 'search' && name !== 'fetch') expect(isRefusal(gave)).toBe(true)
    return asked
  }
  it('G05 does the same work for a file that may not be opened and for one that does not exist', async () => {
    const found: string[] = []
    for (const id of [hidden, elsewhere]) {
      const pairs: (readonly [string, readonly Asked[], readonly Asked[]])[] = []
      for (const what of ['outline', 'content', 'history', 'trace', 'comments'] as const) pairs.push([what, await asks('fetch', { id, what }), await asks('fetch', { id: nothing, what })])
      pairs.push(['download', await asks('download', { id, format: 'office' }), await asks('download', { id: nothing, format: 'office' })])
      pairs.push(['open', await asks('open', { id }), await asks('open', { id: nothing })])
      const opens = async (which: string): Promise<readonly Asked[]> => (await wire.during(() => goesLive(office, ann, which).next('closed'))).asked
      await opens(id)
      pairs.push(['live', await opens(id), await opens(nothing)])
      for (const [what, one, two] of pairs) found.push(...unlike(one, two).map((line) => `${what}: ${line}`))
    }
    found.push(...unlike(await asks('undo', { of: [change] }), await asks('undo', { of: [`c_${'0'.repeat(22)}`] })).map((line) => `undo: ${line}`))
    expect(found).toEqual([])
  }, 600_000)
  it('G05 does the same work for a folder and a search with a hidden file in them and without', async () => {
    const [first = '', second = ''] = folders, found: string[] = []
    found.push(...unlike(await asks('fetch', { id: first }), await asks('fetch', { id: second })).map((line) => `folder: ${line}`))
    found.push(...unlike(await asks('search', { query: 'quokka' }), await asks('search', { query: 'qvokvz' })).map((line) => `search: ${line}`))
    found.push(...unlike(await asks('search', { where: first }), await asks('search', { where: second })).map((line) => `latest: ${line}`))
    expect(found).toEqual([])
  }, 600_000)
})
