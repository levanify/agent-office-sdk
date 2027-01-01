import { createHash } from 'node:crypto'
import { cp, mkdir, mkdtemp, readFile, realpath, rm, symlink, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, relative } from 'node:path'
import { isThere, namesIn } from './if-there.ts'
import { must } from './programs.ts'

export interface Place {
  readonly folder: string
  readonly libraries: string
}
interface Wanted {
  readonly repository: string
  readonly commit: string
}
export const keptFromAgents = [
  'experiments',
  'packages/checks/factory/drill',
  'packages/checks/factory/drill.ts',
  'packages/checks/src/factory',
] as const

const mayNotBeInside = /(^|\/)(\.env(\.(?!example$).*)?|\.local|test-files|reference|\.git)(\/|$)/
const notForTheCheck = ['node_modules', '/.closed/', '/given/', '/test-files'].join('\n')
export const placesFolder = async (): Promise<string> => {
  const folder = process.env['FACTORY_PLACES'] ?? join(tmpdir(), 'agent-office-factory')
  await mkdir(folder, { recursive: true })
  return realpath(folder)
}

const filesIn = async (folder: string): Promise<string> =>
  (await must('find', ['.', '-type', 'f'], { in: folder })).split('\n').toSorted().join('\n')
async function librariesOf(repository: string): Promise<string> {
  const print = createHash('sha256')
      .update(await readFile(join(repository, 'pnpm-lock.yaml')))
      .digest('hex')
      .slice(0, 16),
    places = await placesFolder(),
    ours = join(repository, 'node_modules/.pnpm'),
    whole = await filesIn(ours)
  for (const name of await namesIn(places)) {
    const folder = join(places, name)
    if (name.startsWith(`node-libraries-${print}`) && (await filesIn(folder)) === whole) return folder
  }
  const folder = await mkdtemp(join(places, `node-libraries-${print}-`))
  await must('cp', [process.platform === 'darwin' ? '-c' : '--reflink=auto', '-R', `${ours}/.`, folder], { minutes: 5 })
  return folder
}
const copyLinks = (from: string, to: string, leftOut: RegExp): Promise<void> =>
  cp(from, to, { recursive: true, verbatimSymlinks: true, filter: (path) => !leftOut.test(relative(from, path)) })
async function linkLibraries(repository: string, folder: string, libraries: string): Promise<void> {
  await copyLinks(await realpath(join(repository, 'node_modules')), join(folder, 'node_modules'), /^\.(?!bin(\/|$))/)
  await symlink(libraries, join(folder, 'node_modules/.pnpm'))
  const inside = await namesIn(join(folder, 'packages'))
  for (const part of ['app', 'plugin', ...inside.map((name) => `packages/${name}`)]) {
    const from = join(repository, part, 'node_modules')
    if ((await isThere(join(folder, part))) && (await isThere(from)))
      await copyLinks(from, join(folder, part, 'node_modules'), /^\./)
  }
}
const git = (folder: string, ...args: readonly string[]): Promise<string> =>
  must(
    'git',
    [
      '-c',
      'core.hooksPath=/dev/null',
      '-c',
      'core.fsmonitor=false',
      '-c',
      'user.name=factory',
      '-c',
      'user.email=factory@localhost',
      '-c',
      'commit.gpgsign=false',
      ...args,
    ],
    { in: folder },
  )
export async function commitAll(folder: string, words: string): Promise<void> {
  await git(folder, 'add', '-A')
  await git(folder, 'commit', '--quiet', '--allow-empty', '-m', words)
}

export async function freshCopy({ repository, commit }: Wanted): Promise<Place> {
  const tracked = (await must('git', ['ls-tree', '-r', '--name-only', commit], { in: repository })).split('\n'),
    secret = tracked.find((path) => mayNotBeInside.test(path))
  if (secret !== undefined)
    throw new Error(
      `${secret} is in the repository. It may never reach an agent, so nothing starts before it is removed`,
    )
  const folder = await mkdtemp(join(await placesFolder(), 'place-')),
    libraries = await librariesOf(repository),
    archive = `${folder}.tar`
  await must('git', ['archive', '--format=tar', `--output=${archive}`, commit], { in: repository })
  await must('tar', ['-xf', archive, '-C', folder])
  await rm(archive)
  for (const path of keptFromAgents) await rm(join(folder, path), { recursive: true, force: true })
  await git(folder, 'init', '--quiet', '--initial-branch=main')
  await writeFile(join(folder, '.git/info/exclude'), `${notForTheCheck}\n`)
  await commitAll(folder, 'The code as it was when the report came')
  await linkLibraries(repository, folder, libraries)
  for (const part of ['home', 'tmp', 'doors']) await mkdir(join(folder, '.closed', part), { recursive: true })
  return { folder, libraries }
}
export const removeCopy = ({ folder }: Place): Promise<void> => rm(folder, { recursive: true, force: true })
