import { readdirSync, readFileSync } from 'node:fs'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'

export const root = fileURLToPath(new URL('../../../', import.meta.url))
const folders = ['packages', 'app', 'plugin']
const isOurs = (path) => path !== 'app/dist-chat' && !/(^|\/)node_modules$|^(app|packages\/[^/]+)\/(dist|\.vite)$|^packages\/checks\/(lint|run|factory\/closed\/run)$/.test(path)
const filesIn = (folder) => readdirSync(join(root, folder), { withFileTypes: true }).flatMap((f) => { const path = `${folder}/${f.name}`; return f.isDirectory() ? (isOurs(path) ? filesIn(path) : []) : f.isFile() ? [path] : [] })
export function sourceFiles(only = []) {
  const all = folders.flatMap(filesIn).filter((f) => /\.([cm]?[jt]sx?|md)$/.test(f)).sort()
  return only.length === 0 ? all : all.filter((f) => only.some((o) => f.startsWith(o)))
}
export const read = (file) => readFileSync(join(root, file), 'utf8')
