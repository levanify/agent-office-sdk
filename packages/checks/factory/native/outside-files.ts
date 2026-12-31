import { existsSync, readdirSync, readFileSync } from 'node:fs'
import { join } from 'node:path'
import { Schema } from 'effect'
import { byOffice, same } from './judge.ts'
import { programs, type Program } from './programs.data.ts'
import { captureAll, type Limits, type Stopped } from './session.ts'
import type { Desk, Outcome } from './drive.ts'
import type { Specimen } from './specimen.ts'
import type { Store } from './store.ts'
import { sha } from './digest.ts'
import { unzip } from './unzip.ts'

const shown = Schema.Record(Schema.String, Schema.Record(Schema.String, Schema.String))
const reachesOut =
    /(?:vbaProject|vbaData|connections\.xml|externalLinks?\/|embeddings\/|activeX\/|customUI|webextensions?\/|queryTables?\/|customData|macrosheets\/|dialogsheets\/)/i,
  relationship = /<(?:\w+:)?Relationship\s[^>]*>/g,
  outsideFormula = /<f[^>]*>[^<]*(?:WEBSERVICE|RTD|IMAGE|CALL|REGISTER\.ID|STOCKHISTORY|CUBE\w+|\|[^<]*!)[(<']/i,
  outsideField =
    /<w:instrText[^>]*>\s*(?:INCLUDE\w*|IMPORT|DDE\w*|LINK|DATABASE|RD)\b|w:instr="\s*(?:INCLUDE|DDE|LINK)/i
const leadsOut = (relationships: string): boolean =>
  [...relationships.matchAll(relationship)].some(
    ([one]) => one.includes('TargetMode="External"') && !/Type="[^"]*\/hyperlink"/.test(one),
  )
export function whatReachesOut(bytes: Uint8Array): string | undefined {
  const text = new TextDecoder()
  for (const [name, part] of unzip(bytes)) {
    if (reachesOut.test(name)) return name
    if (name.endsWith('.rels') && leadsOut(text.decode(part))) return name
    if (name.startsWith('word/') && outsideField.test(text.decode(part))) return name
    if (name.startsWith('xl/worksheets/sheet') && outsideFormula.test(text.decode(part))) return name
  }
  return undefined
}
const programOf = (name: string): Program | undefined =>
  (['Excel', 'PowerPoint', 'Word'] as const).find((one) => name.endsWith('.' + programs[one].ending))

interface Told {
  readonly name: string
  readonly said: string
  readonly good: boolean
}
export interface FolderResult {
  readonly told: readonly Told[]
  readonly stopped: readonly Stopped[]
}
const inWords = (outcome: Outcome): string => {
  switch (outcome.kind) {
    case 'saved':
      return 'opened, printed and saved'
    case 'refused':
      return 'REFUSED: ' + outcome.says
    case 'access':
    case 'dialog':
      return 'SHOWED A WINDOW: ' + outcome.title
    case 'too slow':
      return 'DID NOT FINISH in ' + outcome.seconds + ' seconds'
  }
}
export async function openFolder(
  desk: Desk,
  store: Store,
  folder: string,
  limits: Limits,
  say: (line: string) => void,
): Promise<FolderResult> {
  const list = join(folder, 'shown.json'),
    expected = existsSync(list) ? Schema.decodeUnknownSync(shown)(JSON.parse(readFileSync(list, 'utf8'))) : {},
    told: Told[] = [],
    all: Specimen[] = []
  for (const name of readdirSync(folder).sort()) {
    const program = programOf(name)
    if (program === undefined || name.startsWith('~$')) continue
    const bytes = new Uint8Array(readFileSync(join(folder, name))),
      why = whatReachesOut(bytes)
    if (why !== undefined) {
      told.push({ name, said: 'NOT OPENED: it holds ' + why, good: false })
      continue
    }
    const live = Object.entries(expected[name] ?? {}).map(([place, value]) => [place + ' shown', value] as const)
    all.push({
      name: name.replace(/[^\w.-]/g, '_'),
      program,
      make: () => bytes,
      claims: [{ line: 'F01', did: 'a real file goes through us into Office', live: Object.fromEntries(live) }],
    })
  }
  const { captures, stopped } = await captureAll(desk, store, all, limits, { say })
  for (const one of all) {
    const capture = captures.get(one.program + '/' + one.name)
    if (capture === undefined) {
      told.push({ name: one.name, said: 'NOT DONE', good: false })
      continue
    }
    const { outcome } = capture,
      bad =
        outcome.kind === 'saved' && capture.input === sha(one.make())
          ? byOffice(one, { saved: store.saved(one, capture), live: outcome.live, pages: [] }).filter(
              (row) => !same(row),
            )
          : []
    told.push({
      name: one.name,
      said: [
        inWords(outcome),
        ...bad.map(({ at, expected: ours, actual }) => `${at}: ours ${String(ours)}, Office ${String(actual)}`),
      ].join('\n    '),
      good: outcome.kind === 'saved' && bad.length === 0,
    })
  }
  return { told, stopped }
}
