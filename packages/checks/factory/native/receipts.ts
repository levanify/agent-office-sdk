import { mkdirSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { fingerprint } from '../expanded/catalog.ts'
import { references } from '../expanded/native.ts'
import type { Compared } from './judge.ts'
import { same } from './judge.ts'
import { programs, type Program } from './programs.data.ts'
import type { Specimen } from './specimen.ts'
import type { Capture } from './store.ts'

const evidence = 'docs/coverage/evidence/native/'
export interface Proven {
  readonly capture: Capture
  readonly rows: readonly Compared[]
}
export interface Receipt {
  readonly line: string
  readonly path: string
  readonly digest: string
  readonly rows: number
}
const shows =
  (id: string) =>
  ({ line, caps }: Compared): boolean =>
    line === id || caps.includes(id)
type Declared = Pick<Specimen, 'name' | 'program' | 'claims' | 'trap'>
function whyNot(id: string, { name, program }: Declared, all: readonly Proven[]): string | undefined {
  const judged = all.find(({ capture }) => capture.program === program && capture.fixture === name),
    said = id + ' ' + program + '/' + name
  if (judged?.capture.outcome.kind !== 'saved') return said + ' was not opened or not saved'
  const rows = judged.rows.filter(shows(id))
  if (rows.length === 0) return said + ' was not compared'
  return rows.every(same) ? undefined : said + ' differs from what was expected'
}
export function receiptsFor(build: string, declared: readonly Declared[], all: readonly Proven[]) {
  const files = new Map<string, string>(),
    withheld: string[] = [],
    real = declared.filter(({ trap }) => trap === undefined),
    ids = new Set(real.flatMap(({ claims }) => claims.flatMap(({ line, caps = [] }) => [line, ...caps])))
  for (const id of [...ids].sort()) {
    const its = real.filter(({ claims }) => claims.some(({ line, caps = [] }) => line === id || caps.includes(id))),
      gaps = its.flatMap((one) => whyNot(id, one, all) ?? [])
    withheld.push(...gaps)
    if (gaps.length > 0) continue
    for (const program of ['Excel', 'PowerPoint', 'Word'] as const) {
      const own = all.filter(({ capture, rows }) => capture.program === program && rows.some(shows(id)))
      if (own.length > 0) for (const [path, text] of receiptOf(build, id, program, own)) files.set(path, text)
    }
  }
  return { files, withheld }
}
function receiptOf(
  build: string,
  id: string,
  program: Program,
  own: readonly Proven[],
): readonly (readonly [string, string])[] {
  const rows = own.flatMap(({ capture, rows }) =>
    rows.filter(shows(id)).map(({ fixture, at, operation, expected, actual }) => ({
      fixture,
      input: capture.input,
      saved: capture.saved ?? '',
      at,
      operation,
      expected,
      actual,
    })),
  )
  const versions = [
    ...new Set(
      own.flatMap(({ capture }) =>
        capture.outcome.kind === 'saved' ? [capture.outcome.live['program version'] ?? 'unknown'] : [],
      ),
    ),
  ]
  const stem = evidence + [id, program, build.slice(0, 8)].join('-').toLowerCase(),
    body = JSON.stringify({ id, build, rows }, undefined, 2) + '\n',
    matched = rows.length + ' matched'
  const summary = {
    id,
    kind: 'native',
    build,
    run: programs[program].owner + ' opens and saves each file, and our reader opens what it saved',
    fixture: own.map(({ capture }) => capture.fixture).join(', '),
    expected: matched,
    actual: matched,
    client: programs[program].owner + ' ' + versions.join(', ') + ' for Mac',
    scope: 'Only the places and facts listed in the rows, in this program version on macOS',
    provider: 'Synthetic files made by our SDK, with expected results written beforehand',
    path: stem + '-cases.json',
    digest: fingerprint(body),
  }
  references(summary, body)
  return [
    [stem + '-cases.json', body],
    [stem + '.json', JSON.stringify(summary, undefined, 2) + '\n'],
  ]
}
export function writeReceipts(repository: string, files: ReadonlyMap<string, string>): void {
  mkdirSync(join(repository, evidence), { recursive: true })
  for (const [path, text] of files) writeFileSync(join(repository, path), text)
}
