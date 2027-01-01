import { mkdir, readdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { Schema } from 'effect'
import { readIfThere } from '../closed/if-there.ts'
import { must } from '../closed/programs.ts'
import { keepsFolder } from '../gate/before.ts'
import { nativeResults, type TestResult } from '../runtime/junit.ts'
import type { Code } from './all-tests.ts'

type Kind = 'release' | 'speed'
const kept = Schema.Struct({
  commit: Schema.String,
  tests: Schema.Array(
    Schema.Struct({
      file: Schema.String,
      suite: Schema.optional(Schema.Array(Schema.String)),
      title: Schema.String,
      state: Schema.Literals(['passed', 'failed', 'did not run']),
    }),
  ),
})
const evidence = /^docs\/coverage\/(?:claims\.json|evidence\/.+)$/

export async function joinRuns(repository: string, folder: string, kind: Kind): Promise<string> {
  const tests: Omit<TestResult, 'failure'>[] = [],
    seen = new Set<string>()
  let commit: string | undefined
  for (const name of (await readdir(folder)).filter((one) => one.endsWith('.xml')).sort()) {
    const of = /^([a-f0-9]{40})-[\w-]+\.xml$/.exec(name)?.[1]
    if (of === undefined)
      throw new Error(name + ' does not begin with a full commit and the name of a part', { cause: 'nameless part' })
    if (commit !== undefined && of !== commit)
      throw new Error('The parts come from two commits', { cause: 'two commits' })
    commit = of
    const { details, inventory } = nativeResults(await readFile(join(folder, name), 'utf8'), true)
    for (const file of Object.keys(inventory)) {
      if (seen.has(file)) throw new Error(file + ' ran twice', { cause: 'ran twice' })
      seen.add(file)
    }
    tests.push(
      ...details.map(({ file, suite, title, state }) => ({
        file,
        ...(suite === undefined ? {} : { suite }),
        title,
        state,
      })),
    )
  }
  if (commit === undefined) throw new Error('No parts in ' + folder)
  const target = join(keepsFolder(repository), kind)
  await mkdir(target, { recursive: true })
  await writeFile(join(target, commit + '.json'), JSON.stringify({ commit, tests }))
  return commit
}

export async function runBehind(repository: string, code: Code, kind: Kind): Promise<typeof kept.Type | undefined> {
  if (!code.isClean) return undefined
  const commits = (await must('git', ['rev-list', '--first-parent', '-n', '20', code.commit], { in: repository }))
    .trim()
    .split('\n')
  for (const commit of commits) {
    const changed = await must('git', ['diff', '--name-only', commit, code.commit], { in: repository })
    if (changed.split('\n').some((path) => path !== '' && !evidence.test(path))) return undefined
    const text = await readIfThere(join(keepsFolder(repository), kind, commit + '.json'))
    if (text === undefined) continue
    const run = Schema.decodeUnknownSync(kept)(JSON.parse(text))
    return run.commit === commit ? run : undefined
  }
  return undefined
}
