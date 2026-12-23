import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { z } from 'zod'
import type { Claim } from '../expanded/assess.ts'
import type { OfficeRows } from './compared-under.ts'

const summary = z.object({ build: z.string(), path: z.string() }),
  body = z.object({ rows: z.array(z.object({ operation: z.string() })) })
export async function officeRows(repository: string, valid: readonly Claim[]): Promise<readonly OfficeRows[]> {
  const read = (path: string): Promise<string> => readFile(join(repository, path), 'utf8'),
    found: OfficeRows[] = []
  for (const { id, receipts } of valid)
    for (const { report } of receipts.filter(({ kind }) => kind === 'native')) {
      const { build, path } = summary.parse(JSON.parse(await read(report.path))),
        { rows } = body.parse(JSON.parse(await read(path)))
      found.push({ id, build, operations: rows.map(({ operation }) => operation) })
    }
  return found
}
