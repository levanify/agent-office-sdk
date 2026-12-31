import { Effect } from 'effect'
import { execFile } from 'node:child_process'
import { randomBytes } from 'node:crypto'
import { mkdir, readFile, realpath, writeFile } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import { promisify } from 'node:util'
import { ifThere } from '../store/db/if-there.ts'
import { onDisk, type DiskRefused } from '../store/db/trouble.ts'
import { isFile } from './backup.ts'
import { CannotStart } from './cannot-start.ts'

const root = (): string => fileURLToPath(new URL('../../../../', import.meta.url))
export const localFolder = (): string => `${root()}.local/`
export interface OwnDatabase {
  readonly folder: string
  readonly container: string
  readonly volume: string
}
const passwordFileOf = (folder: string): string => `${folder}/.local/database-password`
const withoutEnd = (folder: string): string => folder.replace(/(?<![\\/])[\\/]+$/, '')
const placeOf = (folder: string): Effect.Effect<string> =>
  Effect.map(
    ifThere(() => realpath(folder)),
    (its) => its ?? withoutEnd(folder),
  )
const noDocker = (error: unknown): CannotStart =>
  new CannotStart({
    message: `The local database did not start. Docker has to be installed and running.\n${error instanceof Error ? error.message : String(error)}`,
    cause: error,
  })
const docker = (args: readonly string[], cwd?: string): Effect.Effect<string, CannotStart> =>
  Effect.tryPromise({ try: () => promisify(execFile)('docker', [...args], { cwd }), catch: noDocker }).pipe(
    Effect.map(({ stdout }) => stdout.trim()),
  )

export const mustBeOwn = Effect.fn('mustBeOwn')(function* ({
  folder,
  container,
  volume,
}: OwnDatabase): Effect.fn.Return<void, CannotStart> {
  const found = yield* docker([
    'ps',
    '--all',
    '--filter',
    `name=^/?${container}$`,
    '--format',
    '{{.ID}} {{.Label "com.docker.compose.project.working_dir"}}',
  ])
  if (found !== '') {
    const from = found.slice(found.indexOf(' ') + 1).trim()
    if (found.includes(' ') && from !== '' && (yield* placeOf(from)) === (yield* placeOf(folder))) return
    return yield* new CannotStart({
      message: `There is already a database called ${container} on this computer, and it was started from ${from === '' ? 'somewhere else' : from}, not from ${withoutEnd(folder)}. We have not touched it.
Two copies cannot run at the same time. To use this one, stop the other copy and remove its container:
  docker rm --force ${container}
That keeps its data, which belong to the other copy. If you have moved the folder here, this copy finds them again.`,
    })
  }
  if (
    !(yield* isFile(passwordFileOf(withoutEnd(folder)))) &&
    (yield* docker(['volume', 'ls', '--quiet', '--filter', `name=^${volume}$`])) !== ''
  ) {
    return yield* new CannotStart({
      message: `There are already data of another copy on this computer, in ${volume}, and ${withoutEnd(folder)} does not have their password. We have not touched them.
Start the copy that they belong to, or copy its folder .local here. If nobody needs them any more, remove them:
  docker volume rm ${volume}`,
    })
  }
})
const password = Effect.fn('password')(function* () {
  const passwordFile = passwordFileOf(withoutEnd(root()))
  if (!(yield* isFile(passwordFile))) {
    yield* onDisk(() => mkdir(localFolder(), { recursive: true }))
    yield* onDisk(() => writeFile(passwordFile, randomBytes(24).toString('hex'), { mode: 0o600 }))
  }
  return (yield* onDisk(() => readFile(passwordFile, 'utf8'))).trim()
})
export const startLocalDatabase = Effect.fn('startLocalDatabase')(function* (): Effect.fn.Return<
  { readonly owner: string; readonly password: string },
  CannotStart | DiskRefused
> {
  yield* mustBeOwn({ folder: root(), container: 'agent-office-db', volume: 'agent-office_agent-office-data' })
  const secret = yield* password()
  yield* docker(['compose', 'up', '-d', '--wait'], root())
  return { owner: `postgres://office_owner:${secret}@127.0.0.1:55432/office`, password: secret }
})
