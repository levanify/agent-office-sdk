import { readFileSync } from 'node:fs'
import { createRequire } from 'node:module'
import { relative } from 'node:path'
import { importsIn } from './imports.ts'

const root = process.cwd(),
  { files, changed } = JSON.parse(readFileSync('.closed/dependencies.json', 'utf8'))
const readers = new Map(),
  todo = new Set(files),
  affected = new Set(changed)
for (const file of todo) {
  if (!/\.[jt]sx?$/.test(file)) continue
  for (const path of importsIn(file, readFileSync(file, 'utf8')).all) {
    if (!path.startsWith('.') && !path.startsWith('@office/')) continue
    const target = relative(root, createRequire(root + '/' + file).resolve(path))
    if (target.startsWith('../')) throw new Error('Dependency outside the closed copy')
    const dependents = readers.get(target) ?? new Set()
    dependents.add(file)
    readers.set(target, dependents)
    todo.add(target)
  }
}
for (const path of affected) for (const dependent of readers.get(path) ?? []) affected.add(dependent)
console.log(JSON.stringify(files.filter((path) => affected.has(path))))
