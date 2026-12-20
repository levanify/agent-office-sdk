// node experiments/agent-rules/twins.mjs <folder> [--list]
// Finds functions that do the same thing in different files, whatever their variables are called. Agents write a helper again when they do not see the first one.
import { closeParser, parse, ts } from './parse.mjs'
import { readdirSync, readFileSync } from 'node:fs'
import { join } from 'node:path'
const K = ts.SyntaxKind
/** The shape of a function: its own names are numbered in order, and everything it takes from outside keeps its name. */
export function shape(fn, source) {
  const own = new Map(), parts = []
  const bind = (n) => { if ((ts.isVariableDeclaration(n) || ts.isParameterDeclaration(n) || ts.isBindingElement(n)) && n.name && ts.isIdentifier(n.name) && !own.has(n.name.text)) own.set(n.name.text, `#${own.size}`); ts.forEachChild(n, bind) }
  bind(fn)
  const walk = (n) => { if (ts.isTypeNode(n)) return
    parts.push(ts.isIdentifier(n) ? (ts.isPropertyAccessExpression(n.parent) && n.parent.name === n || (ts.isPropertyAssignment(n.parent) || ts.isShorthandPropertyAssignment(n.parent)) && n.parent.name === n ? `.${n.text}` : own.get(n.text) ?? n.text) : ts.isLiteralExpression(n) || ts.isTemplateLiteralToken(n) ? JSON.stringify(n.text) : K[n.kind])
    ts.forEachChild(n, walk) }
  fn.parameters.forEach(walk); parts.push('=>'); walk(fn.body)
  return parts
}
export async function twins(files, least = 25) {
  const seen = new Map()
  for (const [file, text] of files) {
    const source = await parse(file, text)
    const walk = (n) => {
      if ((ts.isFunctionDeclaration(n) || ts.isArrowFunction(n) || ts.isFunctionExpression(n)) && n.body && !n.modifiers?.some((m) => m.kind === K.DeclareKeyword)) {
        const name = n.name?.text ?? (ts.isVariableDeclaration(n.parent) && ts.isIdentifier(n.parent.name) ? n.parent.name.text : undefined)
        if (name) { const parts = shape(n, source); if (parts.length >= least) { const key = parts.join(' '); seen.set(key, [...seen.get(key) ?? [], { name, file, size: parts.length }]) } }
      }
      ts.forEachChild(n, walk)
    }
    walk(source)
  }
  return [...seen.values()].filter((g) => new Set(g.map((x) => x.file)).size > 1)
}
const folder = process.argv[2]
if (folder && process.argv[1].endsWith('twins.mjs')) {
  const files = readdirSync(folder, { recursive: true, withFileTypes: true }).filter((f) => f.isFile() && /\.tsx?$/.test(f.name) && !/\.d\.ts$|\.(spec|test|stories)\.tsx?$/.test(f.name) && !/node_modules|\/(dist|lib|__tests?__|mocks?|locale|examples)(\/|$)/.test(f.parentPath)).map((f) => join(f.parentPath, f.name))
  const start = performance.now(), found = (await twins(files.map((f) => [f, readFileSync(f, 'utf8')]))).sort((a, b) => b.length - a.length)
  await closeParser()
  console.log(`${files.length} files, ${((performance.now() - start) / 1000).toFixed(1)} s: ${found.length} functions written more than once, ${found.reduce((n, g) => n + g.length, 0)} copies`)
  if (process.argv.includes('--list')) for (const g of found.slice(0, 15)) console.log(`  ${g.length} x ${[...new Set(g.map((x) => x.name))].join(', ')} (${g[0].size})  ${g.slice(0, 2).map((x) => x.file.replace(folder, '')).join('  ')}`)
}
