import { API, SignatureKind, SymbolFlags, TypeFlags } from 'typescript/sync'
import { createFileSystemLayer } from 'typescript/fs'

const changing = new Set(['Array', 'Map', 'Set', 'WeakMap', 'WeakSet', 'WeakRef', 'Date', 'ArrayBuffer', 'SharedArrayBuffer', 'DataView', 'Iterator', 'Generator', 'IterableIterator', 'ArrayIterator', 'MapIterator', 'SetIterator', 'RegExpStringIterator', 'StringIterator'])
const isBytes = (name) => /^(Big)?(Int|Uint|Float)\d+(Clamped)?Array$/.test(name)
const still = new Set(['RegExp', 'Promise', 'PromiseLike', 'Error', 'String', 'Number', 'Boolean', 'Symbol', 'Function', 'Intl'])
const trusted = /^(packages\/core\/src\/define\/|packages\/server\/src\/store\/db\/|packages\/sheet\/src\/values\/define-function)|node_modules\/(zod|@types\/react)\//
const holds = new Set(['ReadonlyArray', 'ReadonlyMap', 'ReadonlySet', 'Promise', 'PromiseLike'])

function askingOf(checker, program, root) {
  const low = root.toLowerCase(), judged = new Map()
  const place = (path) => { const at = path.toLowerCase().startsWith(low) ? path.slice(root.length) : path; return at.includes('node_modules/') ? at.slice(at.lastIndexOf('node_modules/')) : at }
  const homeOf = (symbol) => { const path = symbol?.declarations[0]?.path; return path === undefined ? undefined : place(path) }
  const isLib = (symbol) => /(^|\/)lib(\.[\w.]+)?\.d\.ts$/.test(homeOf(symbol) ?? '')
  const realOf = (symbol) => (symbol !== undefined && (symbol.flags & SymbolFlags.Alias) !== 0 ? checker.getAliasedSymbol(symbol) : symbol)
  const changes = (type, depth = 0) => {
    const known = judged.get(type.id)
    if (known !== undefined || depth > 12) return known === true
    judged.set(type.id, false)
    const says = judge(type, depth + 1)
    judged.set(type.id, says)
    return says
  }
  const judge = (type, depth) => {
    if (type.isUnionType() || type.isIntersectionType()) return type.getTypes().some((t) => changes(t, depth))
    if ((type.flags & TypeFlags.Object) === 0) return false
    const symbol = type.getSymbol(), name = symbol?.name ?? '', home = homeOf(symbol)
    if (checker.isTupleType(type)) return type.getTarget().readonly !== true || checker.getTypeArguments(type).some((t) => changes(t, depth))
    if (isLib(symbol) || /node_modules\/@types\/node\//.test(home ?? '')) {
      if (changing.has(name) || isBytes(name)) return true
      if (holds.has(name)) return checker.getTypeArguments(type).some((t) => changes(t, depth))
      if (still.has(name)) return false
    }
    if (home !== undefined && trusted.test(home)) return false
    if (checker.getSignaturesOfType(type, SignatureKind.Call).length > 0 || checker.getSignaturesOfType(type, SignatureKind.Construct).length > 0) return false
    for (const info of checker.getIndexInfosOfType(type)) if (!info.isReadonly || changes(info.valueType, depth)) return true
    for (const part of checker.getPropertiesOfType(type)) {
      if ((part.flags & SymbolFlags.Method) !== 0) continue
      if (!checker.isReadonlySymbol(part) || changes(checker.getTypeOfSymbol(part), depth)) return true
    }
    return false
  }
  return { checker, homeOf, isLib, realOf, changes, say: (type) => checker.typeToString(type), fileOf: (from, what) => { const found = program.getResolvedModule(`${root}${from}`, what, 99); return found?.resolvedFileName === undefined ? undefined : place(found.resolvedFileName) } }
}

export function openProject(root) {
  const api = new API({ cwd: root }), project = api.createSnapshot({ openProjects: [`${root}tsconfig.json`] }).getProjects()[0]
  return { sourceOf: (file) => project.program.getSourceFile(`${root}${file}`), types: askingOf(project.checker, project.program, root), close: () => { api.close() } }
}
