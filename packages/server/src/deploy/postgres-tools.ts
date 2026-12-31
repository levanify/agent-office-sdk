import { Effect } from 'effect'
import { spawn } from 'node:child_process'
import { createReadStream, createWriteStream } from 'node:fs'
import { pipeline } from 'node:stream/promises'
import { onDisk, type DiskRefused } from '../store/db/trouble.ts'
import { passedOn } from './surroundings.ts'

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
const carryOut = (
  { program, first, settings }: PostgresTools,
  args: readonly string[],
  file: { readonly from: string } | { readonly to: string },
): Effect.Effect<void, DiskRefused> =>
  Effect.suspend(() => {
    const tool = spawn(program, [...first, ...args], {
        stdio: ['pipe', 'pipe', 'pipe'],
        env: { ...passedOn(), ...settings },
      }),
      said: string[] = []
    tool.stderr.setEncoding('utf8').on('data', (text: string) => {
      said.push(text)
    })
    const ended = Effect.callback<void>((resume) => {
      tool.once('error', (error) => {
        resume(Effect.die(error))
      })
      tool.once('close', (code) => {
        resume(
          code === 0
            ? Effect.void
            : Effect.die(new Error(`${args[0] ?? program} did not finish: ${said.join('').trim()}`)),
        )
      })
      return Effect.sync(() => {
        tool.kill()
      })
    })
    if ('from' in file) tool.stdout.resume()
    else tool.stdin.end()
    const passing = onDisk(() =>
      'from' in file
        ? pipeline(createReadStream(file.from), tool.stdin)
        : pipeline(tool.stdout, createWriteStream(file.to, { flags: 'wx', mode: 0o600, flush: true })),
    )
    return Effect.all([ended, passing], { concurrency: 'unbounded', discard: true })
  })
const placeOf = (owner: string): readonly string[] => {
  const { username, pathname } = new URL(owner)
  return ['--username', username, '--dbname', pathname.slice(1)]
}
export const dump = (
  tools: PostgresTools,
  owner: string,
  snapshot: string,
  to: string,
): Effect.Effect<void, DiskRefused> =>
  carryOut(tools, ['pg_dump', '--format', 'custom', '--snapshot', snapshot, ...placeOf(owner)], { to })
export const load = (tools: PostgresTools, owner: string, from: string): Effect.Effect<void, DiskRefused> =>
  carryOut(tools, ['pg_restore', '--exit-on-error', '--single-transaction', ...placeOf(owner)], { from })
