import { mkdir, realpath, rm, writeFile } from 'node:fs/promises'
import { dirname, join } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'
import type { Place } from './fresh-copy.ts'
import { profile } from './profile.ts'
import { must, run, type Ran } from './programs.ts'

export interface Allowed {
  readonly minutes?: number
  readonly shows?: boolean
  readonly database?: { readonly port: number; readonly owner: string }
  readonly models?: string
}
const doorsOfEach = 500,
  blocks = Array.from({ length: 40 }, (_, i) => 20_000 + i * doorsOfEach)

async function quietDoors(): Promise<number> {
  const { out } = await run('/usr/sbin/lsof', ['-nP', '-iTCP', '-sTCP:LISTEN', '-Fn']),
    taken = new Set(
      [...out.matchAll(/:(\d+)$/gm)].map((found) => Math.floor(Number(found[1]) / doorsOfEach) * doorsOfEach),
    ),
    free = blocks.filter((block) => !taken.has(block))
  const chosen = free[Math.floor(Math.random() * free.length)]
  if (chosen === undefined)
    throw new Error(
      'Other programs use a port in every block. A closed place would be able to reach them, so it does not start',
    )
  return chosen
}
export async function runClosed(
  { folder, libraries }: Place,
  command: readonly string[],
  { minutes = 20, shows = false, database, models }: Allowed = {},
): Promise<Ran> {
  const runtime = await realpath(process.execPath),
    closed = join(folder, '.closed'),
    first = database === undefined ? undefined : await quietDoors(),
    [program = '', ...args] = command,
    hook = join(closed, 'own-doors.mjs')
  await rm(join(closed, 'doors'), { recursive: true, force: true })
  await mkdir(join(closed, 'doors'), { recursive: true })
  if (first !== undefined) await must('cp', [fileURLToPath(new URL('./run/own-doors.mjs', import.meta.url)), hook])
  const doors = first === undefined ? [] : Array.from({ length: doorsOfEach }, (_, i) => first + i),
    file = `${folder}.sb`
  await writeFile(
    file,
    profile({
      folder,
      libraries,
      runtime,
      doors,
      ...(database === undefined ? {} : { database: database.port }),
      ...(models === undefined ? {} : { models: await realpath(models) }),
    }),
  )
  const env = {
    PATH: `${dirname(runtime)}:/usr/bin:/bin`,
    HOME: join(closed, 'home'),
    TMPDIR: join(closed, 'tmp'),
    LANG: 'en_US.UTF-8',
    NO_COLOR: '1',
    CLOSED: 'yes',
    ...(first === undefined
      ? {}
      : {
          NODE_OPTIONS: `--import=${pathToFileURL(hook).href}`,
          CLOSED_DOORS: `${first}+${doorsOfEach}`,
          CLOSED_DOORS_TAKEN: join(closed, 'doors'),
        }),
    ...(database === undefined ? {} : { OFFICE_TEST_DATABASE: database.owner }),
  }
  const invoke = program === 'node' ? [runtime, ...args] : command
  try {
    return await run('/usr/bin/sandbox-exec', ['-f', file, ...invoke], { in: folder, env, minutes, shows })
  } finally {
    await rm(file, { force: true })
  }
}
