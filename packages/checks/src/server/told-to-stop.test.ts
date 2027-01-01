import { spawn } from 'node:child_process'
import { once } from 'node:events'
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { scratchDatabase } from '@office/server'
import { Schema } from 'effect'
import { expect, it } from 'vitest'
import { Client } from 'pg'
import { smallService } from './small-service.ts'
import { testDatabase } from './test-office.ts'

async function freePort(): Promise<number> {
  const { port, stop } = await smallService(() => new Response())
  await stop()
  return port
}
const shut = /^(ECONNREFUSED|ECONNRESET|UND_ERR_SOCKET)$/
const whenShut = (error: unknown): 'shut' => {
  const cause = error instanceof Error ? error.cause : undefined
  if (cause instanceof Error && 'code' in cause && shut.test(String(cause.code))) return 'shut'
  throw error
}
const healthOf = (address: string): Promise<number | 'shut'> =>
  fetch(`${address}/health`).then(({ status }) => status, whenShut)
const root = fileURLToPath(new URL('../../../../', import.meta.url)),
  Made = Schema.Struct({ id: Schema.String, request: Schema.String, seen: Schema.String, revision: Schema.Finite })

it('V01 finishes a change that waits for the database when the server is told to stop, and knows it again when it is sent once more [cap:WORK-H4]', async () => {
  const folder = await mkdtemp(join(tmpdir(), 'office-stop-')),
    { owner, password } = await testDatabase(),
    database = await scratchDatabase(owner, password, console.error),
    port = await freePort(),
    address = `http://localhost:${port}`,
    at = new URL(database.owner)
  at.password = ''
  await writeFile(join(folder, 'password'), password)
  const begun = () =>
      spawn(process.execPath, ['app/src/server/serve.ts'], {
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
    server = begun(),
    ended = once(server, 'exit'),
    reported: string[] = [],
    own = new Client(database.owner)
  server.stderr.on('data', (part) => reported.push(String(part)))
  try {
    await own.connect()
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
      await (await send('create', { type: 'spreadsheet', title: 'Plan', changeId: 'g1-made' })).json(),
    )
    let waiting: Promise<number | 'shut'> | undefined
    const change = {
      id: made.id,
      request: made.request,
      seen: [made.seen],
      baseRevision: made.revision,
      changeId: 'g1-written',
      edits: [{ edit: 'setCells', at: 'A1', values: [[120]] }],
    }
    await own.query('begin')
    await own.query('select id from artifact for update')
    waiting = send('edit', change).then(({ status }) => status, whenShut)
    await expect
      .poll(async () => (await database.ask("select 1 from pg_stat_activity where wait_event_type = 'Lock'")).length, {
        timeout: 10_000,
      })
      .toBeGreaterThan(0)
    server.kill('SIGTERM')
    await expect.poll(() => healthOf(address), { timeout: 10_000 }).toBe('shut')
    expect(server.exitCode).toBeNull()
    await own.query('commit')
    expect(await waiting).toBe('shut')
    expect(await ended).toEqual([0, null])
    expect(await database.ask('select revision::int from change')).toEqual([{ revision: made.revision + 1 }])
    expect(reported).toEqual([])
    const again = begun()
    try {
      await expect.poll(() => healthOf(address), { timeout: 60_000, interval: 200 }).toBe(200)
      const answer = await send('edit', change)
      expect([answer.status, await answer.json()]).toMatchObject([200, { revision: made.revision + 1 }])
      expect(await database.ask('select revision::int from change')).toEqual([{ revision: made.revision + 1 }])
    } finally {
      again.kill('SIGKILL')
      await once(again, 'exit')
    }
  } finally {
    server.kill('SIGKILL')
    await own.end()
    await database.drop()
    await rm(folder, { recursive: true, force: true })
  }
}, 120_000)
