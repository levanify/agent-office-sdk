import { Schema } from 'effect'
import { existsSync, globSync, readFileSync } from 'node:fs'
import { availableParallelism, loadavg } from 'node:os'
import { basename, dirname, join } from 'node:path'
import { record } from '../expanded/assess.ts'
import { fingerprint } from '../expanded/catalog.ts'

function buildersIn(repository: string, files: ReadonlySet<string>): ReadonlySet<string> {
  const builders = new Set<string>(),
    claims = join(repository, 'docs/coverage/claims.json')
  if (!existsSync(claims)) return builders
  for (const { tests } of Schema.decodeUnknownSync(Schema.Array(record))(JSON.parse(readFileSync(claims, 'utf8')))) {
    for (const { file, title, digest, fixtures } of tests) {
      if (fixtures === undefined || !files.has(file) || !/\.test\.tsx?$/.test(file)) continue
      for (const fixture of fixtures) {
        const path = fixture.path
        if (builders.has(path) || !files.has(path) || !/\.cases\.tsx?$/.test(path) || dirname(file) !== dirname(path))
          continue
        const source = readFileSync(join(repository, path), 'utf8')
        if (fingerprint(source) !== fixture.digest || /vitest|bun:test|node:test|\b(?:test|it|describe)\b/.test(source))
          continue
        const suite = readFileSync(join(repository, file), 'utf8')
        if (fingerprint(suite) !== digest || !suite.includes(title)) continue
        const loader = file.endsWith('x') ? 'tsx' : 'ts'
        const { imports } = new Bun.Transpiler({ loader }).scan(suite)
        if (imports.some((item) => item.kind === 'import-statement' && item.path === './' + basename(path)))
          builders.add(path)
      }
    }
  }
  return builders
}

const measured = 'packages/checks/src/speed/'
export function discover(repository: string, speed: boolean): readonly string[] {
  const patterns = speed
    ? [measured + '**/*.test.ts']
    : ['packages/*/src/**/*.{test,cases}.{ts,tsx}', 'app/src/**/*.test.{ts,tsx}']
  const files = globSync(patterns, { cwd: repository }).filter(
    (path) => !path.includes('/node_modules/') && (speed || !path.startsWith(measured)),
  )
  const builders = buildersIn(repository, new Set(files))
  return files.filter((path) => !builders.has(path)).sort()
}

export function parallelism(speed: boolean, requested?: string): number {
  if (requested !== undefined && !/^[1-6]$/.test(requested)) throw new Error('Choose one to six workers')
  if (speed || process.env['OFFICE_CHECK_SERIAL'] === '1') return 1
  const free = Math.round(availableParallelism() - (loadavg()[0] ?? 0))
  return requested === undefined ? Math.min(6, Math.max(2, free)) : Number(requested)
}
