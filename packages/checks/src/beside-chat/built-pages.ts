import { execFile } from 'node:child_process'
import { createHash, randomUUID } from 'node:crypto'
import { mkdir, readdir, rename, rm, stat } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { basename, dirname, join } from 'node:path'
import { scheduler } from 'node:timers/promises'
import { fileURLToPath } from 'node:url'
import { promisify } from 'node:util'

const root = fileURLToPath(new URL('../../../../', import.meta.url)), parts = ['app/src/web', 'app/chat.html', 'app/index.html', 'app/vite.config.mjs', ...['core', 'ooxml', 'draw', 'sheet', 'deck', 'doc', 'react'].map((name) => `packages/${name}/src`)] as const
async function sourcesPrint(): Promise<string> {
  const print = createHash('sha256')
  for (const part of parts) {
    const path = join(root, part), whole = await stat(path), files = whole.isFile() ? [path] : (await readdir(path, { recursive: true, withFileTypes: true })).filter((entry) => entry.isFile()).map((entry) => join(entry.parentPath, entry.name)).sort()
    for (const file of files) { const { mtimeMs, size } = await stat(file); print.update(`${file} ${mtimeMs} ${size}\n`) }
  }
  return print.digest('hex').slice(0, 16)
}
export type Built = 'app' | 'chat' | 'chat-while-developing'
const report = (error: unknown): Error => (error instanceof Error ? error : new Error(String(error)))
const isThere = async (folder: string): Promise<boolean> => (await readdir(dirname(folder)).catch((error: unknown): readonly string[] => { if (String(error).includes('ENOENT')) return []; throw error })).includes(basename(folder))
async function build(which: Built, folder: string): Promise<'done' | 'another build is running' | Error> {
  if (await isThere(folder)) return 'done'
  const making = `${folder}-${randomUUID()}`, env = { ...process.env, OFFICE_PAGE: which === 'app' ? 'app' : 'chat', NODE_ENV: which === 'chat-while-developing' ? 'development' : 'production' }
  const no = await promisify(execFile)(process.execPath, ['node_modules/vite/bin/vite.js', 'build', '--outDir', making, '--logLevel', 'error'], { cwd: join(root, 'app'), env }).then(() => undefined, (error: unknown) => report(error))
  if (no !== undefined) return no.message.includes('Found another Vite build process') ? 'another build is running' : no
  await rename(making, folder).catch(async (error: unknown) => { const why = report(error); await rm(making, { recursive: true, force: true }); if (!await isThere(folder)) throw why })
  return 'done'
}
export async function builtPage(which: Built): Promise<string> {
  const folder = join(tmpdir(), 'agent-office-pages', `${which}-${await sourcesPrint()}`)
  await mkdir(dirname(folder), { recursive: true })
  let answer = await build(which, folder)
  for (let tries = 0; answer === 'another build is running' && tries < 200; tries++) { await scheduler.wait(500); answer = await build(which, folder) }
  if (answer !== 'done') throw new Error(`The page "${which}" cannot be built`, { cause: answer })
  return folder
}
