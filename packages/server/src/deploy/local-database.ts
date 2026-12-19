import { execFile } from 'node:child_process'
import { randomBytes } from 'node:crypto'
import { access, mkdir, readFile, realpath, writeFile } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import { promisify } from 'node:util'
import { CannotStart } from './cannot-start.ts'

const root = (): string => fileURLToPath(new URL('../../../../', import.meta.url))
export const localFolder = (): string => `${root()}.local/`
export interface OwnDatabase { readonly folder: string; readonly container: string; readonly volume: string }
const passwordFileOf = (folder: string): string => `${folder}/.local/database-password`
const withoutEnd = (folder: string): string => folder.replace(/(?<![\\/])[\\/]+$/, '')
const isMissing = (error: unknown): boolean => String(error).includes('ENOENT')
const isThere = (path: string): Promise<boolean> => access(path).then(() => true, (error: unknown) => { if (isMissing(error)) return false; throw error })
const placeOf = (folder: string): Promise<string> => realpath(folder).catch((error: unknown) => { if (isMissing(error)) return withoutEnd(folder); throw error })
const noDocker = (error: unknown): CannotStart => new CannotStart(`The local database did not start. Docker has to be installed and running.\n${error instanceof Error ? error.message : String(error)}`, { cause: error })
const docker = (args: readonly string[], cwd?: string): Promise<string> => promisify(execFile)('docker', [...args], { cwd }).then(({ stdout }) => stdout.trim(), (error: unknown) => { throw noDocker(error) })

export async function mustBeOwn({ folder, container, volume }: OwnDatabase): Promise<void> {
  const found = await docker(['ps', '--all', '--filter', `name=^/?${container}$`, '--format', '{{.ID}} {{.Label "com.docker.compose.project.working_dir"}}'])
  if (found !== '') {
    const from = found.slice(found.indexOf(' ') + 1).trim()
    if (found.includes(' ') && from !== '' && await placeOf(from) === await placeOf(folder)) return
    throw new CannotStart(`There is already a database called ${container} on this computer, and it was started from ${from === '' ? 'somewhere else' : from}, not from ${withoutEnd(folder)}. We have not touched it.
Two copies cannot run at the same time. To use this one, stop the other copy and remove its container:
  docker rm --force ${container}
That keeps its data, which belong to the other copy. If you have moved the folder here, this copy finds them again.`)
  }
  if (!await isThere(passwordFileOf(withoutEnd(folder))) && await docker(['volume', 'ls', '--quiet', '--filter', `name=^${volume}$`]) !== '') {
    throw new CannotStart(`There are already data of another copy on this computer, in ${volume}, and ${withoutEnd(folder)} does not have their password. We have not touched them.
Start the copy that they belong to, or copy its folder .local here. If nobody needs them any more, remove them:
  docker volume rm ${volume}`)
  }
}
async function password(): Promise<string> {
  const passwordFile = passwordFileOf(withoutEnd(root()))
  if (!await isThere(passwordFile)) {
    await mkdir(localFolder(), { recursive: true })
    await writeFile(passwordFile, randomBytes(24).toString('hex'), { mode: 0o600 })
  }
  return (await readFile(passwordFile, 'utf8')).trim()
}
export async function startLocalDatabase(): Promise<{ readonly owner: string; readonly password: string }> {
  await mustBeOwn({ folder: root(), container: 'agent-office-db', volume: 'agent-office_agent-office-data' })
  const secret = await password()
  await docker(['compose', 'up', '-d', '--wait'], root())
  return { owner: `postgres://office_owner:${secret}@127.0.0.1:55432/office`, password: secret }
}
