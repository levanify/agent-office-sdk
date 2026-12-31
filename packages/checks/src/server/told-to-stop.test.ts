import { spawn } from 'node:child_process'
import { once } from 'node:events'
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { scratchDatabase } from '@office/server'
import { Schema } from 'effect'
import { expect, it } from 'vitest'
import { testDatabase } from './test-office.ts'

async function freePort(): Promise<number> {
  const probe = Bun.serve({ hostname: '127.0.0.1', port: 0, fetch: () => new Response() }),
    { port } = probe
  await probe.stop(true)
  return port ?? 0
}
const shut = /^(ECONNREFUSED|ConnectionRefused|ConnectionClosed|ECONNRESET)$/
async function healthOf(address: string): Promise<number | 'shut'> {
  try {
    return (await fetch(`${address}/health`)).status
  } catch (error) {
    if (error instanceof Error && 'code' in error && shut.test(String(error.code))) return 'shut'
    throw error
  }
}
const root = fileURLToPath(new URL('../../../../', import.meta.url)),
  Made = Schema.Struct({ id: Schema.String, request: Schema.String, seen: Schema.String, revision: Schema.Finite })

it('V01 finishes a change that waits for the database when the server is told to stop, and then ends well', async () => {
  const folder = await mkdtemp(join(tmpdir(), 'office-stop-')),
    { owner, password } = await testDatabase(),
    database = await scratchDatabase(owner, password, console.error),
    port = await freePort(),
    address = `http://localhost:${port}`,
    at = new URL(database.owner)
  at.password = ''
  await writeFile(join(folder, 'password'), password)
  const server = spawn(process.execPath, ['--no-env-file', '--no-install', 'app/src/server/serve.ts'], {
      cwd: root,
      stdio: ['ignore', 'ignore', 'pipe'],
      env: {
        PATH: process.env['PATH'],
        HOME: folder,
        OFFICE_ADDRESS: address,
        OFFICE_DATABASE: at.toString(),
        OFFICE_DATABASE_PASSWORD_FILE: join(folder, 'password'),
        OFFICE_FILES: join(folder, 'files'),
        OFFICE_HOST: '127.0.0.1',
        OFFICE_PORT: String(port),
      },
    }),
    ended = once(server, 'exit'),
    reported: string[] = [],
    own = new Bun.SQL(database.owner, { max: 1 })
  server.stderr.on('data', (part) => reported.push(String(part)))
  try {
    await expect.poll(() => healthOf(address), { timeout: 60_000, interval: 200 }).toBe(200)
    const key = (await readFile(join(folder, 'files/owner-key'), 'utf8')).trim(),
      signedIn = await fetch(`${address}/access/signin`, {
        method: 'POST',
        redirect: 'manual',
        headers: { origin: address },
        body: new URLSearchParams({ key }),
      }),
      cookie = signedIn.headers.get('set-cookie')?.split(';')[0] ?? ''
    const send = (action: string, body: object): Promise<Response> =>
      fetch(`${address}/v1/${action}`, {
        method: 'POST',
        headers: { origin: address, cookie, 'content-type': 'application/json' },
        body: JSON.stringify(body),
      })
    const made = Schema.decodeUnknownSync(Made)(
      await (await send('create', { type: 'document', title: 'Plan', changeId: 'g1-made' })).json(),
    )
    let waiting: Promise<unknown> | undefined
    await own.begin(async (tx) => {
      await tx`select id from artifact for update`
      waiting = Promise.allSettled([
        send('edit', {
          id: made.id,
          request: made.request,
          seen: [made.seen],
          baseRevision: made.revision,
          changeId: 'g1-renamed',
          edits: [{ edit: 'rename', title: 'April' }],
        }),
      ])
      await expect
        .poll(
          async () => (await database.ask("select 1 from pg_stat_activity where wait_event_type = 'Lock'")).length,
          {
            timeout: 10_000,
          },
        )
        .toBeGreaterThan(0)
      server.kill('SIGTERM')
      await expect.poll(() => healthOf(address), { timeout: 10_000 }).toBe('shut')
      expect(server.exitCode).toBeNull()
    })
    await waiting
    expect(await ended).toEqual([0, null])
    expect(await database.ask('select title from artifact')).toEqual([{ title: 'April' }])
    expect(reported).toEqual([])
  } finally {
    server.kill('SIGKILL')
    await own.close()
    await database.drop()
    await rm(folder, { recursive: true, force: true })
  }
}, 120_000)
