import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { joinedTypes, type Office } from '@office/server'
import { hiddenFiles, type Way } from '../access/hidden-files.ts'
import { fontFolder } from '../access/office-with-real-files.ts'
import { makePlace, openOffice, type Place } from '../server/test-office.ts'

const pairs = Number(process.env['PAIRS'] ?? 2_000)
const timed = async (go: () => Promise<unknown>): Promise<number> => { const began = performance.now(); await go(); return performance.now() - began }
interface Difference { readonly name: string; readonly takes: number; readonly typical: number; readonly least: number; readonly most: number }
async function differenceOf({ name, hidden, none }: Way): Promise<Difference> {
  const differences: number[] = [], times: number[] = []
  for (let n = -20; n < pairs; n++) {
    const turned = n % 2 === 0, one = await timed(turned ? hidden : none), two = await timed(turned ? none : hidden), [there, missing] = turned ? [one, two] : [two, one]
    if (n >= 0) { differences.push(there - missing); times.push(missing) }
  }
  const sorted = differences.sort((a, b) => a - b), at = (place: number): number => sorted[Math.round(Math.min(sorted.length - 1, Math.max(0, place)))] ?? Number.NaN, middle = (sorted.length - 1) / 2, unsure = 1.29 * Math.sqrt(sorted.length)
  return { name, takes: times.sort((a, b) => a - b)[Math.floor(times.length / 2)] ?? 0, typical: at(middle), least: at(middle - unsure), most: at(middle + unsure) }
}
describe('what the time of a reply tells about a hidden file', () => {
  let place: Place, office: Office, ways: readonly Way[]
  beforeAll(async () => { place = await makePlace(); office = openOffice(place, { types: await joinedTypes(fontFolder) }); ({ ways } = await hiddenFiles(place, office, 50)) }, 600_000)
  afterAll(async () => { await office.close(); await place.drop() })

  it('G05 tells less than a millisecond in each way of reading, with 99 of 100 certainty', async () => {
    const all: Difference[] = []
    for (const way of ways) {
      const its = await differenceOf(way)
      all.push(its)
      process.stdout.write(`${its.name}: ${its.takes.toFixed(2)} ms, hidden takes ${its.typical.toFixed(3)} ms longer, between ${its.least.toFixed(3)} and ${its.most.toFixed(3)}\n`)
    }
    expect(all.filter(({ least, most }) => !(least > -1 && most < 1))).toEqual([])
  }, 3_600_000)
})
