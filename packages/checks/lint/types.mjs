import { all, API, SignatureKind, SymbolFlags, TypeFlags } from 'typescript/sync'
import { createFileSystemLayer } from 'typescript/fs'
import { readFileSync } from 'node:fs'
import { ts } from './parse.mjs'

const changing = new Set(['Array', 'Map', 'Set', 'WeakMap', 'WeakSet', 'WeakRef', 'Date', 'ArrayBuffer', 'SharedArrayBuffer', 'DataView', 'Iterator', 'Generator', 'IterableIterator', 'ArrayIterator', 'MapIterator', 'SetIterator', 'RegExpStringIterator', 'StringIterator', 'Buffer'])
const isBytes = (name) => /^(Big)?(Int|Uint|Float)\d+(Clamped)?Array$/.test(name)
const still = new Set(['RegExp', 'Error', 'String', 'Number', 'Boolean', 'Symbol', 'Function', 'URL'])
const holding = new Set(['ReadonlyArray', 'ReadonlyMap', 'ReadonlySet', 'Promise', 'PromiseLike'])
const made = /^packages\/(core\/src\/define|server\/src\/store\/db)\/|^packages\/sheet\/src\/values\/define-function\.ts$|^node_modules\/(zod|@types\/react)\//i

class Asking {
  #api; #root; #facts = new Map()
  constructor(api, project, root) { this.#api = api; this.#root = root; this.checker = project.checker; this.program = project.program }
  place(path) {
    const at = path.toLowerCase().startsWith(this.#root.toLowerCase()) ? path.slice(this.#root.length) : path, inside = at.lastIndexOf('node_modules/')
    return inside < 0 ? at.replace(/^\.examples\/\d+\//, '') : at.slice(inside)
  }
  homeOf(symbol) { const path = symbol?.declarations[0]?.path; return path === undefined ? '' : this.place(path) }
  isLib(symbol) { return /(^|\/)lib(\.[\w.]+)?\.d\.ts$|^node_modules\/@types\/node\//.test(this.homeOf(symbol)) }
  *real(node) {
    const symbol = yield* this.checker.getSymbolAtLocation.gen(node)
    return symbol !== undefined && (symbol.flags & SymbolFlags.Alias) !== 0 ? yield* this.checker.getAliasedSymbol.gen(symbol) : symbol
  }
  *#factOf(type) {
    const { checker } = this, open = (parts) => ({ bad: false, parts }), bad = { bad: true, parts: [] }
    if (type.isUnionType() || type.isIntersectionType()) return open(yield* type.getTypes.gen())
    if ((type.flags & TypeFlags.Object) === 0) return open([])
    const symbol = yield* type.getSymbol.gen(), name = symbol?.name ?? ''
    if (type.isTupleType()) { const target = yield* type.getTarget.gen(); return target.readonly ? open(yield* checker.getTypeArguments.gen(type)) : bad }
    if (this.isLib(symbol)) {
      if (changing.has(name) || isBytes(name)) return bad
      if (holding.has(name)) return open(yield* checker.getTypeArguments.gen(type))
      if (still.has(name)) return open([])
    }
    if (made.test(this.homeOf(symbol))) return open([])
    const [calls, builds, lists, all_] = yield* all(checker.getSignaturesOfType.gen(type, SignatureKind.Call), checker.getSignaturesOfType.gen(type, SignatureKind.Construct), checker.getIndexInfosOfType.gen(type), checker.getPropertiesOfType.gen(type))
    if (calls.length + builds.length > 0) return open([])
    if (lists.some((i) => !i.isReadonly)) return bad
    const parts = all_.filter((p) => (p.flags & SymbolFlags.Method) === 0)
    if (parts.length === 0) return open(lists.map((i) => i.valueType))
    const [[...kept], types] = yield* all(all(...parts.map((p) => checker.isReadonlySymbol.gen(p))), checker.getTypeOfSymbol.gen(parts))
    return kept.includes(false) ? bad : open([...lists.map((i) => i.valueType), ...types])
  }
  *opens(types) { return (yield* all(...types.map((t) => this.#factOf(t)))).map((fact) => fact.bad) }
  *changes(types) {
    let next = types
    for (let depth = 0; depth < 14 && next.length > 0; depth++) {
      const fresh = [...new Map(next.filter((t) => !this.#facts.has(t.id)).map((t) => [t.id, t])).values()], found = yield* all(...fresh.map((t) => this.#factOf(t)))
      for (const [i, fact] of found.entries()) this.#facts.set(fresh[i].id, fact)
      next = next.flatMap((t) => this.#facts.get(t.id).parts).filter((t) => !this.#facts.has(t.id))
    }
    return types.map((t) => this.#reachesBad(t, new Set()))
  }
  #reachesBad(type, seen) {
    if (seen.has(type.id)) return false
    seen.add(type.id)
    const fact = this.#facts.get(type.id)
    return fact !== undefined && (fact.bad || fact.parts.some((t) => this.#reachesBad(t, seen)))
  }
  *fileOf(from, what) {
    const found = yield* this.program.getResolvedModule.gen(`${this.#root}${from}`, what, 99)
    return found?.resolvedFileName === undefined ? undefined : this.place(found.resolvedFileName)
  }
  sourcesOf(files) { return this.answer(...files.map((file) => this.program.getSourceFile.gen(`${this.#root}${file}`))) }
  importsOf(files) {
    const asked = files.flatMap(({ file, source }) => [...new Set(specifiers(source))].map((what) => [file, what])), found = this.answer(...asked.map(([file, what]) => this.fileOf(file, what)))
    return new Map(asked.map(([file, what], i) => [`${file} ${what}`, found[i]]))
  }
  answer(...questions) { return this.#api.batch(...questions) }
  close() { this.#api.close() }
}
const specifiers = (source) => { const found = [], walk = (n) => { if (ts.isStringLiteral(n) && (ts.isImportDeclaration(n.parent) || ts.isExportDeclaration(n.parent) || ts.isCallExpression(n.parent) && n.parent.expression.kind === ts.SyntaxKind.ImportKeyword)) found.push(n.text); ts.forEachChild(n, walk) }; walk(source); return found }

const base = (root) => JSON.parse(readFileSync(`${root}tsconfig.base.json`, 'utf8')).compilerOptions
export function openProject(root) {
  const api = new API({ cwd: root }), project = api.createSnapshot({ openProjects: [`${root}tsconfig.json`] }).getProjects()[0]
  return new Asking(api, project, root)
}
export const exampleFile = (i, file) => `.examples/${i}/${file}`
export function openExamples(root, examples) {
  const at = (i, file) => `${root}${exampleFile(i, file)}`, written = examples.flatMap(({ file, code, beside = {} }, i) => Object.entries({ ...beside, [file]: code }).map(([path, text]) => [at(i, path), text])), api = new API({ cwd: root })
  const paths = { '@office/*/editor': [`${root}packages/*/src/editor/public.ts`], '@office/*': [`${root}packages/*/src/public.ts`], zod: [`${root}packages/core/node_modules/zod`] }
  const made = api.createSnapshot({ fileSystem: createFileSystemLayer(written), createPrograms: [{ rootFiles: examples.map(({ file }, i) => at(i, file)), compilerOptions: { ...base(root), lib: ['lib.es2025.d.ts', 'lib.dom.d.ts', 'lib.dom.iterable.d.ts'], jsx: 4, module: 99, target: 12, moduleResolution: 100, moduleDetection: 3, paths } }] })
  return new Asking(api, made.getProject(made.operation.createdPrograms[0].id), root)
}
