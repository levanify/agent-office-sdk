import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { Schema } from 'effect'
import type { Claim } from '../expanded/assess.ts'
import type { OfficeRows } from './compared-under.ts'

const summary = Schema.Struct({ build: Schema.String, path: Schema.String }),
  body = Schema.Struct({ rows: Schema.Array(Schema.Struct({ operation: Schema.String })) })
export async function officeRows(repository: string, valid: readonly Claim[]): Promise<readonly OfficeRows[]> {
  const read = (path: string): Promise<string> => readFile(join(repository, path), 'utf8'),
    found: OfficeRows[] = []
  for (const { id, receipts } of valid)
    for (const { report } of receipts.filter(({ kind }) => kind === 'native')) {
      const { build, path } = Schema.decodeUnknownSync(summary)(JSON.parse(await read(report.path))),
        { rows } = Schema.decodeUnknownSync(body)(JSON.parse(await read(path)))
      found.push({ id, build, operations: rows.map(({ operation }) => operation) })
    }
  return found
}
