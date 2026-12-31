import { scheduler } from 'node:timers/promises'
import { must, run } from '../closed/programs.ts'

export const testContainer = 'agent-office-tests'
const user = 'office_owner',
  password = 'only-for-tests',
  name = 'office'
const start = [
  `run --detach --name ${testContainer} --publish 127.0.0.1::5432 --tmpfs /var/lib/postgresql/data`,
  `--env POSTGRES_USER=${user} --env POSTGRES_PASSWORD=${password} --env POSTGRES_DB=${name} postgres:16`,
  '-c max_connections=400 -c fsync=off -c synchronous_commit=off -c full_page_writes=off -c autovacuum=off',
]
  .join(' ')
  .split(' ')

export async function databaseOfTests(): Promise<string> {
  const { code, out } = await run('docker', ['inspect', '--format', '{{.State.Running}}', testContainer])
  if (code !== 0) {
    const made = await run('docker', start)
    if (made.code !== 0 && !made.out.includes('already in use'))
      throw new Error(`The database for tests did not start. Docker has to be running.\n${made.out}`)
  } else if (out.trim() !== 'true') await must('docker', ['start', testContainer])
  const asks = ['exec', testContainer, 'pg_isready', '--host', '127.0.0.1', '--username', user, '--dbname', name]
  for (let tries = 0; (await run('docker', asks)).code !== 0; tries++) {
    if (tries === 120) throw new Error('The database for tests is not ready after a minute')
    await scheduler.wait(500)
  }
  const port = Number((await must('docker', ['port', testContainer, '5432/tcp'])).split('\n')[0]?.split(':').at(-1))
  return `postgres://${user}:${password}@127.0.0.1:${port}/${name}`
}
