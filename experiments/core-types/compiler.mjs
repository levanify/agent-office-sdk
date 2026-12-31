// The exact versions are in experiments/package.json. Run `npm ci` there once.
import { readFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { API, flattenDiagnosticMessage } from 'typescript/sync'
import * as ast from 'typescript/ast'
import { createFileSystemLayer } from 'typescript/fs'

const version = (name) => JSON.parse(readFileSync(join(modules, name, 'package.json'), 'utf8')).version
export const here = dirname(fileURLToPath(import.meta.url)), modules = join(here, '../node_modules')
export const ts = { ...ast, forEachChild: (node, visit) => node.forEachChild(visit) }, tsVersion = version('typescript'), effectVersion = version('effect')
const api = new API()

/** The options that the real code will have. These are for an engine: it cannot even name the browser or Node.
 *  `skipLibCheck` is on because other people's declarations do name them. The app checks all of those once, with the browser in view. */
export const strictest = {
  strict: true, noUncheckedIndexedAccess: true, exactOptionalPropertyTypes: true, noImplicitOverride: true, noImplicitReturns: true, noFallthroughCasesInSwitch: true,
  noPropertyAccessFromIndexSignature: true, allowUnreachableCode: false, allowUnusedLabels: false, noUnusedLocals: true, noUnusedParameters: true,
  erasableSyntaxOnly: true, verbatimModuleSyntax: true, isolatedModules: true, noUncheckedSideEffectImports: true, skipLibCheck: true,
  target: 'es2025', lib: ['es2025'], types: [], module: 'esnext', moduleResolution: 'bundler', moduleDetection: 'force', allowImportingTsExtensions: true, noEmit: true, declaration: true,
}
/** Every problem in some files that exist only here, beside the ones on disk. */
export function problems(files, options = {}) {
  const made = api.createSnapshot({ fileSystem: createFileSystemLayer(Object.entries(files)), createPrograms: [{ rootFiles: Object.keys(files), compilerOptions: api.parseJsonConfigFileContent({ compilerOptions: { ...strictest, ...options } }, { configDirectory: here }).options }] })
  const program = made.operation.createdPrograms[0]
  try { return [program.getProgramDiagnostics(), program.getGlobalDiagnostics(), program.getSyntacticDiagnostics(), program.getSemanticDiagnostics(), program.getDeclarationDiagnostics()].flat().map((d) => ({ file: d.fileName ?? d.file?.fileName, code: d.code, text: flattenDiagnosticMessage(d, ' ') })) }
  finally { program[Symbol.dispose]?.(); made[Symbol.dispose]() }
}
export const parse = (name, text) => api.createSourceFile(name, text, { scriptKind: name.endsWith('x') ? ast.ScriptKind.TSX : ast.ScriptKind.TS }).sourceFile
export const transpile = (text, options) => api.transpileModule(text, options).outputText
