import { execFile } from 'node:child_process'
import { randomUUID } from 'node:crypto'
import { readFile } from 'node:fs/promises'
import { promisify } from 'node:util'
import { afterAll, beforeAll, expect, it } from 'vitest'
import { z } from 'zod'

const container = `office-readiness-${randomUUID().slice(0, 8)}`
const docker = async (...args: readonly string[]): Promise<string> =>
  (await promisify(execFile)('docker', [...args])).stdout.trim()
const inside = (command: string): Promise<boolean> =>
  docker('exec', container, 'sh', '-c', command).then(
    () => true,
    () => false,
  )
const probe = z.object({
  services: z.object({
    database: z.object({ healthcheck: z.object({ test: z.tuple([z.literal('CMD-SHELL'), z.string()]) }) }),
  }),
})

beforeAll(async () => {
  await docker(
    ...['run', '--rm', '--detach', '--pull', 'never', '--name', container, '--memory=640m', '--memory-swap=640m'],
    ...['--env', 'POSTGRES_USER=office_owner', '--env', 'POSTGRES_DB=office'],
    ...['--env', 'POSTGRES_HOST_AUTH_METHOD=trust', '--tmpfs', '/var/lib/postgresql/data:rw,size=224m'],
    ...['postgres:16', 'postgres', '-c', 'listen_addresses='],
  )
}, 60_000)
afterAll(() => docker('rm', '--force', container))

it('V01 calls a new database ready only when it answers over the network, as its first server does not [cap:WORK-H4]', async () => {
  const compose = await readFile(new URL('../../../../compose.yaml', import.meta.url), 'utf8'),
    [, ready] = probe.parse(Bun.YAML.parse(compose)).services.database.healthcheck.test
  await expect.poll(() => inside('pg_isready -q && ! pg_isready -q -h 127.0.0.1'), { timeout: 30_000 }).toBe(true)
  expect(await inside(ready)).toBe(false)
}, 60_000)
