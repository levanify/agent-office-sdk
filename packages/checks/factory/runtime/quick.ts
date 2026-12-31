import { execFileSync } from 'node:child_process'
import { existsSync, readFileSync } from 'node:fs'
import { join } from 'node:path'
import { Schema } from 'effect'
import type { Seconds } from './shares.ts'

const longestInQuick = 5,
  Catalogue = Schema.Record(Schema.String, Schema.Record(Schema.String, Schema.Array(Schema.String)))

export function provenIn(repository: string): ReadonlySet<string> {
  const file = join(repository, 'catalogue.json')
  if (!existsSync(file)) return new Set()
  const kinds = Object.values(Schema.decodeUnknownSync(Catalogue)(JSON.parse(readFileSync(file, 'utf8'))))
  return new Set(
    kinds.flatMap((kind) => Object.values(kind).flatMap((tests) => tests.map((one) => one.split(': ')[0] ?? ''))),
  )
}
export function changedSince(repository: string, base: string): ReadonlySet<string> {
  const git = (...args: readonly string[]): string => execFileSync('git', args, { cwd: repository, encoding: 'utf8' }),
    from = git('merge-base', base, 'HEAD').trim()
  return new Set(
    (git('diff', '--name-only', '-z', from) + git('ls-files', '--others', '--exclude-standard', '-z')).split('\0'),
  )
}
export const quickOf = (files: readonly string[], seconds: Seconds, always: ReadonlySet<string>): readonly string[] =>
  files.filter((file) => always.has(file) || (seconds[file] ?? 0) <= longestInQuick)
