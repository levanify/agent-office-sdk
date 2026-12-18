import { execFile } from 'node:child_process'
import { randomBytes } from 'node:crypto'
import { access, mkdir, readFile, writeFile } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import { promisify } from 'node:util'
import { CannotStart } from './cannot-start.ts'

const root = (): string => fileURLToPath(new URL('../../../../', import.meta.url))
export const localFolder = (): string => `${root()}.local/`

async function password(): Promise<string> {
  const passwordFile = `${localFolder()}database-password`
  const there = await access(passwordFile).then(() => true, (error: unknown) => { if (String(error).includes('ENOENT')) return false; throw error })
  if (!there) {
    await mkdir(localFolder(), { recursive: true })
    await writeFile(passwordFile, randomBytes(24).toString('hex'), { mode: 0o600 })
  }
  return (await readFile(passwordFile, 'utf8')).trim()
}
export async function startLocalDatabase(): Promise<{ readonly owner: string; readonly password: string }> {
  const secret = await password()
  await promisify(execFile)('docker', ['compose', 'up', '-d', '--wait'], { cwd: root() }).catch((error: unknown) => {
    throw new CannotStart(`The local database did not start. Docker has to be installed and running.\n${error instanceof Error ? error.message : String(error)}`, { cause: error })
  })
  return { owner: `postgres://office_owner:${secret}@127.0.0.1:55432/office`, password: secret }
}
