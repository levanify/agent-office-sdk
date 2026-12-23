import { mkdirSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { fingerprint } from '../expanded/catalog.ts'
import { references } from '../expanded/native.ts'
import type { Compared } from './judge.ts'
import { same } from './judge.ts'
import { programs, type Program } from './programs.data.ts'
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
export function receiptsFor(build: string, all: readonly Proven[]): ReadonlyMap<string, string> {
  const files = new Map<string, string>(),
    lines = new Set(all.flatMap(({ rows }) => rows.map(({ line }) => line)))
  for (const line of [...lines].sort())
    for (const program of ['Excel', 'PowerPoint', 'Word'] as const) {
      const own = all.filter(
        ({ capture, rows }) => capture.program === program && rows.some((one) => one.line === line),
      )
      if (own.length === 0) continue
      const receipt = receiptOf(build, line, program, own)
      if (receipt !== undefined) for (const [path, text] of receipt) files.set(path, text)
    }
  return files
}
function receiptOf(
  build: string,
  line: string,
  program: Program,
  own: readonly Proven[],
): readonly (readonly [string, string])[] | undefined {
  const rows = own.flatMap(({ capture, rows }) =>
    rows
      .filter((one) => one.line === line)
      .map(({ fixture, at, operation, expected, actual }) => ({
        fixture,
        input: capture.input,
        saved: capture.saved ?? '',
        at,
        operation,
        expected,
        actual,
      })),
  )
  if (
    own.some(({ capture }) => capture.outcome.kind !== 'saved') ||
    !own.every(({ rows }) => rows.filter((one) => one.line === line).every(same))
  )
    return undefined
  const versions = [
    ...new Set(
      own.flatMap(({ capture }) =>
        capture.outcome.kind === 'saved' ? [capture.outcome.live['program version'] ?? 'unknown'] : [],
      ),
    ),
  ]
  const stem = evidence + [line, program, build.slice(0, 8)].join('-').toLowerCase(),
    body = JSON.stringify({ id: line, build, rows }, undefined, 2) + '\n',
    matched = rows.length + ' matched'
  const summary = {
    id: line,
    kind: 'native',
    build,
    run: programs[program].owner + ' opens, saves a copy and a PDF, and our reader opens the copy',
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
