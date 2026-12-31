import ts from 'typescript-5'
import { readdirSync, readFileSync } from 'node:fs'
import { join, relative } from 'node:path'
export const found = new Map()
globalThis.__found = found
export async function loadAll(root, isSchema) {
  Bun.plugin({ name: 'open', setup(b) {
    b.onLoad({ filter: /\/(packages|app)\/.*src\/.*\.tsx?$/ }, ({ path }) => {
      const text = readFileSync(path, 'utf8'), loader = path.endsWith('x') ? 'tsx' : 'ts'
      if (!path.startsWith(root) || path.includes('node_modules')) return { contents: text, loader }
      const names = [], source = ts.createSourceFile(path, text, ts.ScriptTarget.Latest, true)
      const add = (n) => ts.isIdentifier(n) ? names.push(n.text) : n.elements.forEach((e) => e.name && add(e.name))
      for (const s of source.statements) if (ts.isVariableStatement(s) && !s.modifiers?.some((m) => m.kind === ts.SyntaxKind.DeclareKeyword)) s.declarationList.declarations.forEach((d) => add(d.name))
      return { contents: `${text}\n;globalThis.__found.set(${JSON.stringify(relative(root, path))}, { ${names.map((n) => `${JSON.stringify(n)}: () => ${n}`).join(', ')} })`, loader }
    })
  } })
  const files = []
  const walk = (dir) => { for (const e of readdirSync(dir, { withFileTypes: true })) { if (['node_modules', 'dist', 'engine', 'public'].includes(e.name)) continue; const p = join(dir, e.name); if (e.isDirectory()) walk(p); else if (/\.tsx?$/.test(e.name) && !/\.test\.|\.d\.ts$|-cases\.ts|main\.|file-worker|start\.ts/.test(e.name)) files.push(p) } }
  for (const p of ['core', 'ooxml', 'draw', 'sheet', 'deck', 'doc', 'pdf', 'server', 'react', 'office-addins']) walk(join(root, 'packages', p, 'src'))
  walk(join(root, 'app/src'))
  const failed = [], isEntry = /^(await |void )|process\.argv|import\.meta\.main|startLocally\(|startLocalDatabase\(\)/m
  for (let i = files.length - 1; i >= 0; i--) if (files[i].includes('/app/src/server/') && !/settings|trial|openai-chat|selection-chat|example-chat/.test(files[i]) || isEntry.test(readFileSync(files[i], 'utf8'))) files.splice(i, 1)
  for (const f of files) { try { await import(f) } catch (e) { failed.push(`${relative(root, f)}: ${String(e).slice(0, 160)}`) } }
  const schemas = new Map(), seen = new Set()
  const look = (key, v, depth) => {
    if (v === null || (typeof v !== 'object' && typeof v !== 'function')) return
    if (isSchema(v)) { schemas.set(key, v); return }
    if (depth === 0 || typeof v === 'function' || seen.has(v) && depth < 3) return
    seen.add(v)
    if (Array.isArray(v)) { v.slice(0, 400).forEach((x, i) => look(`${key}[${x?.name ?? i}]`, x, depth - 1)); return }
    if (v instanceof Map) { [...v].slice(0, 400).forEach(([k, x]) => look(`${key}<${String(k)}>`, x, depth - 1)); return }
    for (const k of Object.keys(v).slice(0, 400)) { let x; try { x = v[k] } catch { continue } look(`${key}.${k}`, x, depth - 1) }
  }
  for (const [file, names] of [...found].sort(([a], [b]) => a < b ? -1 : 1)) for (const [n, get] of Object.entries(names)) { let v; try { v = get() } catch { continue } look(`${file}#${n}`, v, 3) }
  return { schemas, failed, files: files.length }
}
