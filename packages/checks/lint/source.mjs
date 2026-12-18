import { readdirSync, readFileSync } from 'node:fs'
import { join, relative } from 'node:path'
import { fileURLToPath } from 'node:url'

export const root = fileURLToPath(new URL('../../../', import.meta.url))
const folders = ['packages', 'app', 'plugin']
export function sourceFiles(only = []) {
  const all = folders.flatMap((folder) => readdirSync(join(root, folder), { recursive: true, withFileTypes: true })
    .filter((f) => f.isFile() && !/node_modules|\/(dist|lint|run|fixtures)(\/|$)/.test(f.parentPath))
    .map((f) => relative(root, join(f.parentPath, f.name))))
    .filter((f) => /\.(tsx?|md)$/.test(f) && !f.endsWith('.d.ts'))
  return only.length === 0 ? all : all.filter((f) => only.some((o) => f.startsWith(o)))
}
export const read = (file) => readFileSync(join(root, file), 'utf8')
