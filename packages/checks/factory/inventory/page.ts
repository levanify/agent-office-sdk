import type { TestResult } from '../runtime/junit.ts'
import { basics, type Entry, type Facts, type Product } from './entry.ts'

export type Outcome = 'passed' | 'failed' | 'not run'
export function outcomeOf(files: readonly string[], ran: ReadonlyMap<string, TestResult['state']>): Outcome {
  const states = files.map((file) => ran.get(file))
  if (states.includes('failed')) return 'failed'
  return states.length > 0 && states.every((state) => state === 'passed') ? 'passed' : 'not run'
}
export function statesByFile(results: readonly TestResult[]): ReadonlyMap<string, TestResult['state']> {
  const states = new Map<string, TestResult['state']>()
  for (const { file, state } of results) if (states.get(file) !== 'failed') states.set(file, state)
  return states
}
const shown = (entry: Entry, basic: (typeof basics)[number]): string => {
  const why = entry.without?.[basic]
  if (why === undefined) return 'yes'
  return why === 'open' ? '**missing**' : `– (${why})`
}
export function pageOf(
  products: readonly Product[],
  facts: Facts,
  ran: ReadonlyMap<string, TestResult['state']>,
  commit: string,
): string {
  const lines = ['# Feature inventory', '', `Made from the code and the tests at ${commit}. Do not edit this page.`]
  for (const { name, entries, edits, functions } of products) {
    lines.push('', `## ${name}`, '')
    lines.push(
      `${entries.length} features, ${edits.length} edits${functions.length === 0 ? '' : `, ${functions.length} formula functions`}.`,
      '',
      '| ID | Feature | Edits | Works | Saved | Undone | Refused | Speed test | Test files | Last run |',
      '| --- | --- | --- | --- | --- | --- | --- | --- | ---: | --- |',
    )
    for (const entry of entries) {
      const files = facts.tests.get(entry.id) ?? []
      lines.push(
        `| ${[
          entry.id,
          entry.name,
          entry.edits.join(', '),
          ...basics.map((basic) => shown(entry, basic)),
          entry.isTimed === true ? 'yes' : '',
          files.length,
          outcomeOf(files, ran),
        ].join(' | ')} |`,
      )
    }
  }
  return `${lines.join('\n')}\n`
}
