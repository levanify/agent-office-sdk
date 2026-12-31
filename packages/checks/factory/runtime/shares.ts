import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { elementsOf, readXml, type Element } from '@office/ooxml'
import { Schema } from 'effect'
import { missingCases, type Inventory } from './inventory.ts'
import { InvalidRun, successfulRun } from './junit.ts'

export type Seconds = Readonly<Record<string, number>>
const secondsOfAnUnknownFile = 1,
  longestStart = 10,
  Known = Schema.Record(Schema.String, Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0)))
export const knownSeconds = (repository: string): Seconds =>
  Schema.decodeUnknownSync(Known)(
    JSON.parse(readFileSync(join(repository, 'packages/checks/factory/runtime/seconds.json'), 'utf8')),
  )
const casesIn = (node: Element): number =>
  elementsOf(node).reduce(
    (sum, child) => sum + (child.name === 'testcase' ? Number(child.attributes['time'] ?? 0) : casesIn(child)),
    0,
  )
export function secondsIn(reports: readonly string[]): Seconds {
  const lasted = reports.flatMap((raw) =>
    elementsOf(readXml(raw)).map((suite): readonly [string, number] => [
      suite.attributes['file'] ?? '',
      Math.round(Math.min(Number(suite.attributes['time'] ?? 0), casesIn(suite) + longestStart)),
    ]),
  )
  return Object.fromEntries(
    lasted.filter(([, seconds]) => seconds > secondsOfAnUnknownFile).sort(([a], [b]) => (a < b ? -1 : 1)),
  )
}
export function sharesOf(files: readonly string[], seconds: Seconds, count: number): readonly (readonly string[])[] {
  const shares = Array.from({ length: count }, () => ({ total: 0, files: new Array<string>() })),
    lasts = (file: string): number => seconds[file] ?? secondsOfAnUnknownFile
  for (const file of [...files].sort().sort((a, b) => lasts(b) - lasts(a))) {
    const lightest = shares.reduce((least, share) => (share.total < least.total ? share : least))
    lightest.total += lasts(file)
    lightest.files.push(file)
  }
  return shares.map((share) => share.files.sort())
}
export function shareOf(files: readonly string[], seconds: Seconds, asked: string): readonly string[] {
  const [, part = '', parts = ''] = /^([1-9]\d?)\/([1-9]\d?)$/.exec(asked) ?? []
  if (part === '' || Number(part) > Number(parts)) throw new InvalidRun(`Choose a share like 3/12, not ${asked}`)
  const share = sharesOf(files, seconds, Number(parts))[Number(part) - 1] ?? []
  if (share.length === 0) throw new InvalidRun(`There are fewer files than shares in ${asked}`)
  return share
}
export function putTogether(
  reports: readonly string[],
  files: readonly string[],
  expected: Inventory,
): { readonly files: number; readonly cases: number } {
  const together: Record<string, Inventory[string]> = {}
  let cases = 0
  for (const report of reports) {
    const { tests, inventory } = successfulRun(report)
    cases += tests.length
    for (const [file, titles] of Object.entries(inventory)) {
      if (Object.hasOwn(together, file)) throw new InvalidRun(`${file} ran in two shares`)
      together[file] = titles
    }
  }
  const left = files.filter((file) => !Object.hasOwn(together, file)),
    lost = missingCases(expected, together)
  if (left.length > 0) throw new InvalidRun(`${left.length} test files did not run, starting with ${left[0]}`)
  if (lost.length > 0)
    throw new InvalidRun(`${lost.length} verified cases missing, starting with ${JSON.stringify(lost[0])}`)
  return { files: Object.keys(together).length, cases }
}
