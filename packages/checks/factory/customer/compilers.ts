import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { z } from 'zod'
import { readIfThere } from '../closed/if-there.ts'

export const wanted = ['5.9', '6.0', '7.1'] as const
export interface Compiler { readonly version: string; readonly program: string }
const Card = z.object({ version: z.string() })
const places = ['node_modules/typescript', 'node_modules/typescript-5', 'node_modules/typescript-6', 'experiments/node_modules/typescript-5', 'experiments/node_modules/typescript-6'] as const
export async function compilersIn(repository: string): Promise<ReadonlyMap<string, Compiler>> {
  const found = new Map<string, Compiler>()
  for (const place of places) {
    if (await readIfThere(join(repository, place, 'package.json')) === undefined) continue
    const { version } = Card.parse(JSON.parse(await readFile(join(repository, place, 'package.json'), 'utf8'))), line = wanted.find((one) => version.startsWith(`${one}.`))
    if (line !== undefined && !found.has(line)) found.set(line, { version, program: join(repository, place, 'bin/tsc') })
  }
  return found
}
