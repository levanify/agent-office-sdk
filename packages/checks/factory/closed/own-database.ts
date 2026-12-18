import { randomBytes } from 'node:crypto'
import { scheduler } from 'node:timers/promises'
import { must, run } from './programs.ts'

export interface OwnDatabase { readonly port: number; readonly owner: string; readonly stop: () => Promise<void> }
const image = 'postgres:16'
export async function ownDatabase(): Promise<OwnDatabase | undefined> {
  if ((await run('docker', ['image', 'inspect', image])).code !== 0) return undefined
  const name = `agent-office-factory-${randomBytes(4).toString('hex')}`, password = randomBytes(18).toString('hex'), inside = (...args: readonly string[]) => ['exec', '-i', '-u', 'postgres', name, 'psql', '-X', '-q', '-v', 'ON_ERROR_STOP=1', ...args]
  await must('docker', ['run', '--detach', '--rm', '--name', name, '--publish', '127.0.0.1::5432', '--env', `POSTGRES_PASSWORD=${randomBytes(18).toString('hex')}`, image, '-c', 'max_connections=400', '-c', 'fsync=off', '-c', 'full_page_writes=off', '-c', 'autovacuum=off'])
  const stop = async (): Promise<void> => { await must('docker', ['stop', '--time', '1', name]) }
  for (let tries = 0; (await run('docker', inside('-h', '127.0.0.1', '-c', 'select 1'))).code !== 0 && tries < 120; tries++) await scheduler.wait(500)
  await must('docker', inside('-f', '-'), { says: `create role office_owner login createdb createrole nosuperuser password '${password}';\ncreate database office owner office_owner;\n` }).catch(async (error: unknown) => { await stop(); throw error })
  const port = Number((await must('docker', ['port', name, '5432/tcp'])).trim().split('\n')[0]?.split(':').at(-1))
  return { port, owner: `postgres://office_owner:${password}@127.0.0.1:${port}/office`, stop }
}
