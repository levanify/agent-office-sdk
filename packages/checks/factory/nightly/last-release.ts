import { Schema } from 'effect'
import { writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { readIfThere } from '../closed/if-there.ts'
import { Night } from './measures.ts'
import type { Done } from './night.ts'
import type { Step } from './steps.data.ts'

const file = 'packages/checks/factory/nightly/last-release.json'
export async function lastRelease(repository: string): Promise<Night | undefined> {
  const kept = await readIfThere(join(repository, file))
  return kept === undefined ? undefined : Schema.decodeUnknownSync(Night)(JSON.parse(kept))
}
export function whyNoBaseline({
  done,
  steps,
  unsaved,
  quiet,
}: {
  readonly done: readonly Done[]
  readonly steps: readonly Step[]
  readonly unsaved: number
  readonly quiet: boolean
}): readonly string[] {
  const bad = steps.filter((step) => done.find((one) => one.step.name === step.name)?.state !== 'passed')
  return [
    ...(bad.length === 0 ? [] : [`these steps did not pass: ${bad.map((step) => step.name).join(', ')}`]),
    ...(unsaved === 0 ? [] : [`${unsaved} files are not committed`]),
    ...(quiet ? [] : ['the computer was busy, so its times say nothing']),
  ]
}
export async function keepAsRelease(repository: string, night: Night): Promise<string> {
  await writeFile(join(repository, file), `${JSON.stringify(night, undefined, 2)}\n`)
  return file
}
