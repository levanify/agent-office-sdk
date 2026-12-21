import { globSync } from 'node:fs'
import { parse, ts } from './parse.mjs'

const places = ['*.{ts,mjs,js}', '{packages,app,plugin,packaging}/**/*.{mts,cts,mjs,cjs,js}', 'packaging/**/*.ts', 'packages/checks/{lint,run}/**/*.ts']
const leftOut = (name) => name === 'app/dist-chat' || ['node_modules', 'dist', '.vite'].includes(name.split('/').at(-1))
export const scriptFiles = (root, only = []) => globSync(places, { cwd: root, exclude: leftOut }).filter((file) => only.length === 0 || only.some((o) => file.startsWith(o))).sort()
const isText = (n) => n !== undefined && (ts.isStringLiteral(n) || ts.isNoSubstitutionTemplateLiteral(n))
const loaded = (n) => ts.isImportDeclaration(n) || ts.isExportDeclaration(n) ? n.moduleSpecifier : ts.isCallExpression(n) && (n.expression.kind === ts.SyntaxKind.ImportKeyword || ts.isIdentifier(n.expression) && n.expression.text === 'require') ? n.arguments[0] : undefined
export async function absoluteImports(file, text) {
  const lines = [], look = (n) => { const what = loaded(n); if (isText(what) && /^(\/|file:|[a-zA-Z]:[\\/])/.test(what.text)) lines.push(text.slice(0, what.pos).split('\n').length); ts.forEachChild(n, look) }
  look(await parse(file, text))
  return lines
}
