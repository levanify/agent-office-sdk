import { existsSync } from 'node:fs'
import { join } from 'node:path'
import { Schema } from 'effect'
import { original } from '../expanded/catalog.ts'
import { isCaseGone, movedOutAt } from '../expanded/moved-out.ts'

export type Inventory = Readonly<Record<string, readonly (readonly string[])[]>>
const inventory = Schema.Record(
  Schema.String,
  Schema.Array(Schema.Array(Schema.String.check(Schema.isMinLength(1))).check(Schema.isMinLength(1))).check(
    Schema.isMinLength(1),
  ),
)

export function missingCases(expected: Inventory, actual: Inventory): readonly (readonly string[])[] {
  const lost: string[][] = []
  for (const [file, cases] of Object.entries(expected)) {
    const remaining = new Map<string, number>()
    for (const path of actual[file] ?? []) {
      const key = JSON.stringify(path)
      remaining.set(key, (remaining.get(key) ?? 0) + 1)
    }
    for (const path of cases) {
      const key = JSON.stringify(path),
        count = remaining.get(key) ?? 0
      if (count === 0) lost.push([file, ...path])
      else remaining.set(key, count - 1)
    }
  }
  return lost
}

export async function baseline(repository: string, mode: 'release' | 'speed' = 'release'): Promise<Inventory> {
  const verified = Schema.decodeUnknownSync(inventory)(
      JSON.parse(await original(repository, mode === 'speed' ? 'speed-inventory.json' : 'test-inventory.json')),
    ),
    moved = await movedOutAt(repository)
  return Object.fromEntries(
    Object.entries(verified)
      .map(([file, cases]) => [file, cases.filter((path) => !isCaseGone(moved, file, path.at(-1) ?? ''))] as const)
      .filter(([, cases]) => cases.length > 0),
  )
}

export const verifiedIn = (verified: Inventory, files: readonly string[]): Inventory =>
  Object.fromEntries(Object.entries(verified).filter(([file]) => files.includes(file)))

export async function requireBaseline(
  repository: string,
  actual: Inventory,
  files: readonly string[] | 'every file',
): Promise<void> {
  if (files !== 'every file' && !existsSync(join(repository, 'docs/coverage/test-inventory.json'))) return
  const verified = await baseline(repository),
    missing = missingCases(files === 'every file' ? verified : verifiedIn(verified, files), actual)
  if (missing.length > 0)
    throw new Error(String(missing.length) + ' verified cases missing, starting with ' + JSON.stringify(missing[0]))
}
