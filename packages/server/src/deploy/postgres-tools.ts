import { Effect } from 'effect'
import { spawn } from 'node:child_process'
import { createReadStream, createWriteStream } from 'node:fs'
import { pipeline } from 'node:stream/promises'

export interface PostgresTools {
  readonly program: string
  readonly first: readonly string[]
  readonly settings?: Readonly<Record<string, string>>
}
export const toolsInContainer = (container = 'agent-office-db'): PostgresTools => ({
  program: 'docker',
  first: ['exec', '--interactive', container],
})

export function toolsBesideUs(owner: string): PostgresTools {
  const { hostname, port, password } = new URL(owner)
  return {
    program: 'env',
    first: [],
    settings: { PGHOST: hostname, PGPORT: port === '' ? '5432' : port, PGPASSWORD: decodeURIComponent(password) },
  }
}
const carryOut = Effect.fn('carryOut')(function* (
  { program, first, settings }: PostgresTools,
  args: readonly string[],
  file: { readonly from: string } | { readonly to: string },
) {
  const tool = spawn(program, [...first, ...args], {
      stdio: ['pipe', 'pipe', 'pipe'],
      env: { ...process.env, ...settings },
    }),
    said: string[] = []
  tool.stderr.setEncoding('utf8').on('data', (text: string) => {
    said.push(text)
  })
  const ended = new Promise<void>((done, failed) => {
    tool.once('error', failed)
    tool.once('close', (code) => {
      if (code === 0) done()
      else failed(new Error(`${args[0] ?? program} did not finish: ${said.join('').trim()}`))
    })
  })
  if ('from' in file) tool.stdout.resume()
  else tool.stdin.end()
  yield* Effect.all(
    [
      ended,
      'from' in file
        ? pipeline(createReadStream(file.from), tool.stdin)
        : pipeline(tool.stdout, createWriteStream(file.to, { flags: 'wx', mode: 0o600, flush: true })),
    ],
    { concurrency: 'unbounded' },
  )
})
const placeOf = (owner: string): readonly string[] => {
  const { username, pathname } = new URL(owner)
  return ['--username', username, '--dbname', pathname.slice(1)]
}
export const dump = (tools: PostgresTools, owner: string, snapshot: string, to: string): Effect.Effect<void> =>
  carryOut(tools, ['pg_dump', '--format', 'custom', '--snapshot', snapshot, ...placeOf(owner)], { to })
export const load = (tools: PostgresTools, owner: string, from: string): Effect.Effect<void> =>
  carryOut(tools, ['pg_restore', '--exit-on-error', '--single-transaction', ...placeOf(owner)], { from })
