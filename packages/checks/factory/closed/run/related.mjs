import { readFileSync } from 'node:fs'
import { dirname, relative } from 'node:path'

const root = process.cwd(), { files, changed } = JSON.parse(readFileSync('.closed/dependencies.json', 'utf8'))
const readers = new Map(), todo = new Set(files), affected = new Set(changed)
const parsers = new Map(['ts', 'tsx', 'js', 'jsx'].map((loader) => [loader, new Bun.Transpiler({ loader })]))
for (const file of todo) {
  const parser = parsers.get(file.split('.').at(-1))
  if (!parser) continue
  const imports = parser.scanImports(readFileSync(file, 'utf8'))
  for (const { path } of imports) {
    if (!path.startsWith('.') && !path.startsWith('@office/')) continue
    const target = relative(root, Bun.resolveSync(path, dirname(root + '/' + file)))
    if (target.startsWith('../')) throw new Error('Dependency outside the closed copy')
    const dependents = readers.get(target) ?? new Set()
    dependents.add(file)
    readers.set(target, dependents)
    todo.add(target)
  }
}
for (const path of affected) for (const dependent of readers.get(path) ?? []) affected.add(dependent)
console.log(JSON.stringify(files.filter((path) => affected.has(path))))
