import { mkdir, mkdtemp, rm, stat, writeFile } from 'node:fs/promises'
import { resolve, join } from 'node:path'
import { keptFromAgents, placesFolder } from '../closed/fresh-copy.ts'
import { isThere } from '../closed/if-there.ts'
import { must } from '../closed/programs.ts'

export interface ChangedFile { readonly path: string; readonly how: 'added' | 'changed' | 'removed'; readonly plain: boolean }
export interface Change { readonly patch: string; readonly files: readonly ChangedFile[] }
interface Asked { readonly repository: string; readonly base: string; readonly change: string }

const hows = { A: 'added', D: 'removed' } as const
function filesIn(raw: string): readonly ChangedFile[] {
  return [...raw.matchAll(/:\d+ (\d+) \w+ \w+ (\w)\0([^\0]+)\0/g)].map(([, mode = '', letter = '', path = '']) => ({ path, how: letter === 'A' || letter === 'D' ? hows[letter] : 'changed', plain: ['100644', '100755', '000000'].includes(mode) }))
}
const isOnlyAbsent = ({ path, how }: ChangedFile): boolean => how === 'removed' && keptFromAgents.some((kept) => path === kept || path.startsWith(`${kept}/`))

export async function readChange({ repository, base, change }: Asked): Promise<Change> {
  const work = await mkdtemp(join(await placesFolder(), 'reading-')), here = { in: repository }, ignored = join(work, 'ignored'), found = await isThere(change) ? await stat(change) : undefined, isFolder = found?.isDirectory()
  const gitFolder = (await must('git', ['rev-parse', '--absolute-git-dir'], here)).trim(), objects = resolve(repository, (await must('git', ['rev-parse', '--git-path', 'objects'], here)).trim())
  await mkdir(join(work, 'objects'))
  await writeFile(ignored, '.closed/\ngiven/\n')
  const env = { ...process.env, GIT_DIR: gitFolder, GIT_WORK_TREE: isFolder === true ? resolve(change) : repository, GIT_INDEX_FILE: join(work, 'index'), GIT_OBJECT_DIRECTORY: join(work, 'objects'), GIT_ALTERNATE_OBJECT_DIRECTORIES: objects }, git = (...args: readonly string[]): Promise<string> => must('git', ['-c', `core.excludesFile=${ignored}`, '-c', 'core.fsmonitor=false', ...args], { in: isFolder === true ? resolve(change) : repository, env })
  try {
    await git('read-tree', base)
    if (isFolder === true) await git('add', '-A')
    else if (found?.size === 0) return { files: [], patch: '' }
    else if (isFolder === false) await git('apply', '--cached', '--whitespace=nowarn', resolve(change))
    else await git('read-tree', change)
    const files = filesIn(await git('diff', '--cached', '--raw', '--no-renames', '-z', base)).filter((file) => !(isFolder === true && isOnlyAbsent(file)))
    return { files, patch: files.length === 0 ? '' : await git('diff', '--cached', '--binary', '--no-renames', '--no-color', '--no-ext-diff', '--no-textconv', base, '--', ...files.map((file) => `:(top,literal)${file.path}`)) }
  } finally { await rm(work, { recursive: true, force: true }) }
}
