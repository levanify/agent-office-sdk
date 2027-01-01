import { execFile } from 'node:child_process'
import { createHash, randomUUID } from 'node:crypto'
import { constants } from 'node:fs'
import { cp, mkdir, readdir, readFile, realpath, rename, rm, stat, symlink, utimes, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, relative } from 'node:path'
import { scheduler } from 'node:timers/promises'
import { fileURLToPath } from 'node:url'
import { promisify } from 'node:util'

export type Built = 'app' | 'chat' | 'chat-while-developing'
const root = fileURLToPath(new URL('../../../../', import.meta.url)),
  packages = ['core', 'ooxml', 'draw', 'sheet', 'deck', 'doc', 'pdf', 'react'].map((name) => `packages/${name}`)
const parts = [
    'bun.lock',
    'bunfig.toml',
    'app/package.json',
    'app/vite.config.mjs',
    'app/index.html',
    'app/chat.html',
    'app/in-chat.html',
    'app/src/web',
    'packages/draw/fonts',
    ...packages.flatMap((path) => [`${path}/package.json`, `${path}/src`]),
  ] as const,
  installed = ['app', ...packages].map((path) => `${path}/node_modules`)
const isTest = (path: string): boolean => /\.(test|cases)\.tsx?$/.test(path),
  aDay = 86_400_000,
  longestBuild = 1_800_000
const codeOf = (error: unknown): unknown => (error instanceof Error && 'code' in error ? error.code : undefined)
async function unless<T>(code: string, does: () => Promise<T>): Promise<T | undefined> {
  try {
    return await does()
  } catch (error) {
    if (codeOf(error) === code) return undefined
    throw error
  }
}

const hostPath = 'app/src/web/our-app.tsx'
async function contentsIn(from: string, guest?: string): Promise<string> {
  const print = createHash('sha256')
  for (const part of parts) {
    const path = join(from, part),
      files = (await stat(path)).isFile()
        ? [path]
        : (await readdir(path, { recursive: true, withFileTypes: true }))
            .filter((entry) => entry.isFile() && !isTest(entry.name))
            .map((entry) => join(entry.parentPath, entry.name))
            .sort()
    for (const file of files) {
      const bytes =
        guest !== undefined && file === join(from, hostPath) ? new TextEncoder().encode(guest) : await readFile(file)
      print.update(`${relative(from, file)} ${bytes.length}\n`).update(bytes)
    }
  }
  return print.digest('hex').slice(0, 16)
}
async function copyTo(folder: string): Promise<void> {
  for (const part of [...parts, ...installed])
    await cp(join(root, part), join(folder, part), {
      recursive: true,
      verbatimSymlinks: true,
      mode: constants.COPYFILE_FICLONE,
      filter: (path) => !isTest(path) && !/node_modules[\\/]\.(?:vite|contract)/.test(path),
    })
  await symlink(join(root, 'node_modules'), join(folder, 'node_modules'))
}
const isInUse = async (folder: string): Promise<boolean> =>
  (await unless('ENOENT', async () => {
    const now = new Date()
    await utimes(folder, now, now)
    return true
  })) ?? false
async function tidy(home: string): Promise<void> {
  for (const name of await readdir(home)) {
    const path = join(home, name),
      its = await unless('ENOENT', () => stat(path))
    if (its !== undefined && Date.now() - its.mtimeMs > aDay) await rm(path, { recursive: true, force: true })
  }
}
async function isLeft(lock: string): Promise<boolean> {
  const its = await unless('ENOENT', async () => ({
    by: Number(await readFile(lock, 'utf8')),
    since: (await stat(lock)).mtimeMs,
  }))
  if (its === undefined) return false
  if (Date.now() - its.since > longestBuild) return true
  return (
    its.by !== 0 && (await unless('ESRCH', () => Promise.resolve().then(() => process.kill(its.by, 0)))) === undefined
  )
}
async function alone<T>(lock: string, does: () => Promise<T>): Promise<T> {
  while (
    (await unless('EEXIST', async () => {
      await writeFile(lock, String(process.pid), { flag: 'wx' })
      return true
    })) === undefined
  ) {
    if (await isLeft(lock)) await rm(lock, { force: true })
    else await scheduler.wait(500)
  }
  try {
    return await does()
  } finally {
    await rm(lock, { force: true })
  }
}
async function make(which: Built, home: string, guest?: string): Promise<string> {
  const since = performance.now()
  const sources = join(home, `sources-${randomUUID()}`),
    out = join(home, `${which}-${randomUUID()}`)
  try {
    await copyTo(sources)
    if (guest !== undefined) await writeFile(join(sources, hostPath), guest)
    const folder = join(home, `${which}-${await contentsIn(sources)}`)
    if (await isInUse(folder)) return folder
    await promisify(execFile)(
      process.execPath,
      [
        '--no-env-file',
        '--no-install',
        join(root, 'app/node_modules/vite/bin/vite.js'),
        'build',
        '--outDir',
        out,
        '--logLevel',
        'error',
      ],
      {
        cwd: join(sources, 'app'),
        env: {
          ...process.env,
          OFFICE_PAGE: which === 'app' ? 'app' : 'chat',
          NODE_ENV: which === 'chat-while-developing' ? 'development' : 'production',
        },
      },
    )
    await unless('ENOTEMPTY', () => rename(out, folder))
    const seconds = ((performance.now() - since) / 1_000).toFixed(1)
    process.stderr.write(`Built the page ${which}${guest === undefined ? '' : ' of a guest'} in ${seconds} s\n`)
    return folder
  } finally {
    for (const left of [sources, out]) await rm(left, { recursive: true, force: true })
  }
}
export async function builtPage(which: Built, guest?: string): Promise<string> {
  const home = join(await realpath(tmpdir()), 'agent-office-pages')
  await mkdir(home, { recursive: true })
  const folder = join(home, `${which}-${await contentsIn(root, guest)}`)
  if (await isInUse(folder)) return folder
  return alone(`${folder}.lock`, async () => {
    if (await isInUse(folder)) return folder
    await tidy(home)
    return make(which, home, guest)
  })
}
