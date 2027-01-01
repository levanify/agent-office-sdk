import { copyFile, rm, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { Schema } from 'effect'
import type { Place } from '../closed/fresh-copy.ts'
import { runClosed } from '../closed/run-closed.ts'
import { discover } from '../runtime/discovery.ts'
import { testsThatDriveChrome } from './protected.data.ts'

export function allTests(place: Place): readonly string[] {
  const files = discover(place.folder, false).filter(
    (file) => !file.startsWith('packages/checks/src/factory/') && !file.startsWith(testsThatDriveChrome),
  )
  if (files.length === 0) throw new Error('No tests in the closed copy')
  return files
}

export async function relatedTests(place: Place, changed: readonly string[]): Promise<readonly string[]> {
  const files = allTests(place),
    script = '.closed/related.mjs',
    scripts = ['related.mjs', 'imports.ts'],
    inputs = join(place.folder, '.closed/dependencies.json')
  for (const name of scripts)
    await copyFile(new URL(`../closed/run/${name}`, import.meta.url), join(place.folder, '.closed', name))
  try {
    await writeFile(inputs, JSON.stringify({ files, changed }))
    const { code, out } = await runClosed(place, ['node', script])
    if (code !== 0) return files
    const selected = new Set(Schema.decodeUnknownSync(Schema.Array(Schema.String))(JSON.parse(out)))
    return files.filter((path) => selected.has(path))
  } finally {
    await rm(inputs, { force: true })
    for (const name of scripts) await rm(join(place.folder, '.closed', name), { force: true })
  }
}
