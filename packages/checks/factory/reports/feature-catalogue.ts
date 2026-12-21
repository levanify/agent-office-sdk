import { coverageGap } from '../release/original-review.ts'
import type { Feature } from './feature-record.ts'
import { z } from 'zod'
import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import type { verifyAt } from '../expanded/verify.ts'
import { numbersOf, type Ran } from '../release/standing.ts'
import { officeSaid, ownerSaid } from '../release/judged.data.ts'
import { linesIn, unitsIn } from '../release/plan.ts'
import { v1At } from '../expanded/v1.ts'
import type { Code } from '../release/all-tests.ts'

const products = new Map([
  ['Sheets', /^(SH-|FN-|S\d|N\d|CMD-SPREADSHEET-|WORK-[SF]\d|XLSX-|EDITOR-FORMULA)/],
  ['Docs', /^(DO-|W\d|CMD-DOCUMENT-|WORK-D\d)/],
  ['Decks', /^(SL-|D\d|CMD-DECK-|WORK-T\d)/],
  ['Boards', /^(BO-|CMD-BOARD-|WORK-B\d)/],
  ['Tables', /^(RT-|CMD-(TABLE|RECORDS)-|WORK-A\d)/],
  ['PDF', /^(PD-|CMD-PDF-|WORK-P\d)/],
  ['Charts', /^(H\d|WORK-C\d)/],
  ['Agent chat', /^(CHAT-|U\d|WORK-I3)/],
  ['SDK & API', /^(SDK-|ROUTE-|ACTION-|C\d|T\d|WORK-K\d)/],
  ['Collaboration', /^(E\d|L\d|G\d|WORK-L\d)/],
  ['Access & hosting', /^(O\d|P\d|V\d|WORK-H\d)/],
] satisfies [string, RegExp][])
export function productOf(id: string, family: string): string {
  if (family === 'Office') return 'Office add-ins'
  if (family === 'Plot' || family === 'Chart') return 'Charts'
  for (const [name, pattern] of products) if (pattern.test(id)) return name
  return 'Shared platform'
}
export function testState(count: number, states: readonly Ran['state'][] | undefined): string {
  if (states?.includes('failed')) return 'Failed'
  if (count === 0) return 'No case'
  if (states === undefined) return 'Not run'
  return states.length === count && states.every((state) => state === 'passed') ? 'Passed' : 'Incomplete'
}
export const pageData = (items: readonly unknown[]): string => JSON.stringify(items).replaceAll('<', '\\u003c')
type Registry = Pick<Awaited<ReturnType<typeof verifyAt>>, 'ledger' | 'errors'>
export async function catalogue(
  root: string,
  code: Code,
  registry: Registry,
  results: readonly Ran[] | undefined,
  manifestRoot = root,
): Promise<Feature[]> {
  const scope = await v1At(manifestRoot)
  const published = z
    .record(z.string(), z.string().regex(/^v[0-9]+[.][0-9]+[.][0-9]+(?:-[a-z0-9.-]+)?$/))
    .parse(JSON.parse(await readFile(join(manifestRoot, 'docs/coverage/released.json'), 'utf8')))
  const read = (file: string) => readFile(join(root, 'docs', file), 'utf8')
  const [caps, units] = await Promise.all([read('capabilities.md'), read('build-units.md')])
  const required = new Set(
    unitsIn(units)
      .filter((unit) => unit.needsOwner && !ownerSaid.some((entry) => entry.unit === unit.name))
      .map((unit) => unit.name),
  )
  const ran = code.isClean ? results : undefined
  const lookup = new Map(ran?.map((test) => [test.file + '\n' + test.title, test.state]))
  const links = new Map<string, string[]>()
  const link = (a: string, b: string) => links.set(a, [...(links.get(a) ?? []), b])
  for (const [key, ids] of Object.entries(scope.active))
    for (const id of ids) {
      link(key, id)
      link(id, key)
    }
  for (const row of registry.ledger)
    for (const parent of row.parents) {
      link(row.id, parent)
      link(parent, row.id)
    }
  const items: Feature[] = linesIn(caps).map((line) => {
    const tests = ran?.filter((t) => numbersOf(t.title).includes(line.id))
    const tested =
      tests === undefined
        ? 'Not run'
        : testState(
            tests.length,
            tests.map((t) => t.state),
          )
    const gaps: string[] = []
    const gap = coverageGap(line.id, tests ?? [])
    if (gap !== undefined) gaps.push(gap)
    if (tested !== 'Passed') gaps.push('Passing cases')
    if (line.judge === 'Office' && !officeSaid.some((j) => j.line === line.id)) gaps.push('Native Office comparison')
    if (required.has(line.unit)) gaps.push('Owner review ' + line.unit)
    const row = caps.split('\n').find((text) => text.startsWith('| ' + line.id + ' |'))
    return {
      id: line.id,
      published: published[line.id] ?? 'Unreleased',
      name: line.does,
      product: productOf(line.id, 'Original'),
      family: 'Original',
      scope: 'Original',
      status: 'Baseline',
      tested,
      evidence: tests?.map((t) => t.title + ' · ' + t.file) ?? [],
      gaps,
      related: links.get(line.id) ?? [],
      criterion: row?.split('|')[3]?.trim() ?? line.does,
      owner: 'Unit ' + line.unit,
      gate: gaps.length > 0 ? 'On hold' : 'Review coverage',
    }
  })
  for (const row of registry.ledger) {
    const key = row.id
    const states =
      ran === undefined ? undefined : row.tests.map((t) => lookup.get(t.file + '\n' + t.title) ?? 'did not run')
    const gaps = new Set(row.missing)
    if (row.childrenOnHold.length > 0) gaps.add(row.childrenOnHold.length + ' open dependencies')
    if (registry.errors.length > 0) gaps.add('Invalid registry')
    const scopeName = Object.hasOwn(scope.active, key) ? 'V1' : scope.deferred.includes(key) ? 'Deferred' : 'Supporting'
    items.push({
      id: key,
      published: published[key] ?? 'Unreleased',
      name: row.family === 'Command' ? row.operation : row.purpose,
      product: productOf(key, row.family),
      family: row.family,
      scope: scopeName,
      status:
        row.implementation === 'partial'
          ? 'Partial'
          : row.implementation === 'implemented'
            ? 'Implemented'
            : 'Unassessed',
      tested: testState(row.tests.length, states),
      evidence: row.tests.map((t) => t.title + ' · ' + t.file),
      gaps: [...gaps],
      related: links.get(key) ?? [],
      criterion: row.acceptance,
      owner: row.ownership?.primary ?? 'main',
      gate: ran !== undefined && row.release === 'ready' && registry.errors.length === 0 ? 'Eligible' : 'On hold',
    })
  }
  return items
}
