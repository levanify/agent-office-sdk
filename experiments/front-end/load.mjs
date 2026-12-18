// Loads our TypeScript, and React, from experiments/node_modules.
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { createRequire } from 'node:module'
import { transpile } from '../core-types/compiler.mjs'
const src = join(import.meta.dirname, 'src')
export const compile = (file, jsx = {}) => transpile(readFileSync(join(src, file), 'utf8'), { fileName: file, compilerOptions: { target: 12, module: 1, jsx: 2, jsxFactory: 'h', ...jsx } })
export const reactFolder = () => join(import.meta.dirname, '..')
const cache = new Map()
/** `given` replaces what a file may ask for, such as react. */
export async function load(file, given = {}, change = (code) => code) {
  if (cache.has(file)) return cache.get(file)
  const own = {}, wanted = [...readFileSync(join(src, file), 'utf8').matchAll(/from '\.\/([\w.]+)'/g)].map((m) => m[1])
  for (const f of wanted) own[`./${f}`] = await load(f, given, change)
  const exports = {}; new Function('exports', 'require', 'h', change(compile(file), file))(exports, (name) => own[name] ?? given[name] ?? (() => { throw new Error(`${file} may not use ${name}`) })(), given.h)
  cache.set(file, exports); return exports
}
export const forget = () => cache.clear()
export const requireFrom = (folder) => createRequire(join(folder, 'package.json'))
