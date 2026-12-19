import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { joinedTypes, type Office } from '@office/server'
import { makePlace, openOffice, type Place } from '../server/test-office.ts'
import { hiddenFiles, type HiddenFiles } from './hidden-files.ts'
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
    const [x, y] = [a.get(name), b.get(name)], theFileItself = x?.times ?? 0
    return x?.times === y?.times && Math.abs((x?.rows ?? 0) - (y?.rows ?? 0)) <= theFileItself ? [] : [`${name}: ${x?.times ?? 0}x${x?.rows ?? 0} and ${y?.times ?? 0}x${y?.rows ?? 0}`]
  })
}
describe('what the database does for a hidden file and for none', () => {
  let place: Place, office: Office, wire: WatchedWire, its: HiddenFiles
  beforeAll(async () => {
    place = await makePlace()
    for (const setting of tellsItsWork(new URL(place.database.owner).pathname.slice(1))) await place.database.ask(setting)
    wire = await watchedWire(place.database.owner)
    office = openOffice({ ...place, database: { ...place.database, owner: wire.owner } }, { types: await joinedTypes(fontFolder) })
    its = await hiddenFiles(place, office, 2_000)
  }, 600_000)
  afterAll(async () => { await office.close(); await wire.close(); await place.drop() })

  it('G05 is the same work in every way of reading, also when the hidden file is open in the memory of the server', async () => {
    await its.boss.read(its.hidden)
    const found: string[] = []
    for (const { name, hidden, none } of its.ways) {
      for (const go of [hidden, none, hidden, none]) await go()
      const one = await wire.during(hidden), two = await wire.during(none)
      expect([name, one.asked.length > 0]).toEqual([name, true])
      found.push(...unlike(one.asked, two.asked).map((line) => `${name}: ${line}`))
    }
    const matches = /^search: +select e\.artifact_id, .* \| \d Bitmap (?:Heap|Index) Scan search_entry|^search: +select e\.artifact_id, .* \| \d Bitmap Index Scan search_words/
    expect(found.filter((line) => !matches.test(line))).toEqual([])
  }, 600_000)
})
