import { execFile } from 'node:child_process'
import { createHash, randomUUID } from 'node:crypto'
import { access, mkdir, readdir, rename, rm, stat } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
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
export async function builtPage(which: 'app' | 'chat'): Promise<string> {
  const folder = join(tmpdir(), 'agent-office-pages', `${which}-${await sourcesPrint()}`)
  if (await access(folder).then(() => true, () => false)) return folder
  const making = `${folder}-${randomUUID()}`
  await mkdir(join(tmpdir(), 'agent-office-pages'), { recursive: true })
  await promisify(execFile)(process.execPath, ['node_modules/vite/bin/vite.js', 'build', '--outDir', making, '--logLevel', 'error'], { cwd: join(root, 'app'), env: { ...process.env, OFFICE_PAGE: which } })
  await rename(making, folder).catch(async () => { await rm(making, { recursive: true, force: true }); await access(folder) })
  return folder
}
