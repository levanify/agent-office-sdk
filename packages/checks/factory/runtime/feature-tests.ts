import { Schema } from 'effect'
import { existsSync, readFileSync } from 'node:fs'
import { join } from 'node:path'
import { record } from '../expanded/assess.ts'

export function testsOf(repository: string, all: readonly string[], feature: string): readonly string[] {
  const claims = join(repository, 'docs/coverage/claims.json'),
    marker = `[cap:${feature}]`
  const linked = existsSync(claims)
    ? Schema.decodeUnknownSync(Schema.Array(record))(JSON.parse(readFileSync(claims, 'utf8')))
        .filter(({ id }) => id === feature)
        .flatMap(({ tests }) => tests.map(({ file }) => file))
    : []
  const files = all.filter(
    (file) => linked.includes(file) || readFileSync(join(repository, file), 'utf8').includes(marker),
  )
  if (files.length === 0) throw new Error('No test names the feature ' + feature)
  return files
}
