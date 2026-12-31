// Our own rules. Each has the mistake it stops, a message that names the fix, and a pair that proves it works.
import { parse, ts } from './parse.mjs'
import { engines, find, isEditor, isTest, judgePath, layers, libraries, realFile, resolve } from './places.mjs'
const K = ts.SyntaxKind
const isText = (n) => n !== undefined && (ts.isStringLiteral(n) || ts.isNoSubstitutionTemplateLiteral(n))
/** Other people's code has no place in our map, so it is judged as if it were an engine. */
const isEngine = ({ file, engine }) =>
  engine ?? (find(file)?.runs === 'anywhere' && engines.has(owner(file)) && !isEditor(file) && !isTest(file))
/** Every way to bring in other code: import, export from, import(), and import types. */
const importedFrom = (n) =>
  (ts.isImportDeclaration(n) || ts.isExportDeclaration(n)) && n.moduleSpecifier
    ? n.moduleSpecifier.text
    : ts.isCallExpression(n) && n.expression.kind === K.ImportKeyword && isText(n.arguments[0])
      ? n.arguments[0].text
      : ts.isImportTypeNode(n) && ts.isLiteralTypeNode(n.argument)
        ? n.argument.literal.text
        : undefined
/** Every comment, and no text that only looks like one. */
export function comments(source) {
  const found = new Map(),
    text = source.text,
    add = (list) => list?.forEach((c) => found.set(c.pos, { at: c.pos, text: text.slice(c.pos, c.end) }))
  const walk = (n) => {
    if (n.kind === K.JsxText) return
    if (n.pos !== n.end || n.kind === K.EndOfFile) {
      add(ts.getLeadingCommentRanges(text, n.pos))
      add(ts.getTrailingCommentRanges(text, n.end))
    }
    if (n.kind < K.FirstJSDocNode || n.kind > K.LastJSDocNode) n.getChildren(source).forEach(walk)
  }
  walk(source)
  return [...found.values()]
}
/** Where a package sits. A package that is not in the register has no place, so it is refused. */
const rank = (p) => layers.findIndex((l) => l.includes(p))
const owner = (file) => file.match(/^(?:packages\/)?([\w-]+)\//)?.[1]
const bare = (x) => (ts.isParenthesizedExpression(x) || ts.isNonNullExpression(x) ? bare(x.expression) : x)
const said = (x) => {
  const at = bare(x)
  return ts.isPropertyAccessExpression(at)
    ? `${said(at.expression)}.${at.name.text}`
    : ts.isElementAccessExpression(at) && isText(at.argumentExpression)
      ? `${said(at.expression)}.${at.argumentExpression.text}`
      : at.getText()
}
const isOfEffect = (n, name) =>
  n
    .getSourceFile()
    .statements.some(
      (s) =>
        ts.isImportDeclaration(s) &&
        importedFrom(s) === 'effect' &&
        s.importClause?.namedBindings?.elements?.some((e) => e.name.text === name && !e.propertyName),
    )
/** class Own extends Schema.TaggedError<Own>()('Own', {...}) {} has nothing of its own, so it promises exactly what its parent does. */
function isToldError(n, up) {
  if (!up || !ts.isCallExpression(up) || !ts.isCallExpression(up.expression) || n.members.length > 0) return false
  const { expression: made, arguments: given } = up,
    own = n.name?.text
  return (
    made.expression.getText() === 'Schema.TaggedError' &&
    made.arguments.length === 0 &&
    made.typeArguments?.length === 1 &&
    made.typeArguments[0].getText() === own &&
    given.length === 2 &&
    isText(given[0]) &&
    given[0].text === own &&
    ts.isObjectLiteralExpression(given[1]) &&
    isOfEffect(n, 'Schema')
  )
}
const calls = (n, name) => ts.isCallExpression(n) && said(n.expression) === name
/** Components, hooks, and everything else that runs in the page. */
const isPage = ({ file, engine }) =>
  engine ??
  (!isTest(file) && (find(file)?.runs === 'browser' || isEditor(file) || /^(app|packages\/react)\/src\//.test(file)))
const inside = (n, test) => {
  let found = false
  const walk = (x) => {
    if (found) return
    if (test(x)) {
      found = true
      return
    }
    ts.forEachChild(x, walk)
  }
  walk(n)
  return found
}
/** What something is called at home, whatever it is called here, and also when it is only passed on. */
const specifierOf = (n) =>
  ts.isImportSpecifier(n)
    ? n.parent.parent.parent.moduleSpecifier
    : ts.isExportSpecifier(n)
      ? n.parent.parent.moduleSpecifier
      : undefined
const takes = (n, from) => (specifierOf(n)?.text === from ? (n.propertyName ?? n.name).text : undefined)
/** A name that this file imports or makes itself is not the one that the page offers. */
const declaredHere = (n) => {
  if (!ts.isIdentifier(n)) return false
  let top = n
  while (!ts.isSourceFile(top)) top = top.parent
  return top.statements.some(
    (s) =>
      (ts.isImportDeclaration(s) &&
        s.importClause?.namedBindings &&
        ts.isNamedImports(s.importClause.namedBindings) &&
        s.importClause.namedBindings.elements.some((e) => e.name.text === n.text)) ||
      (ts.isVariableStatement(s) && s.declarationList.declarations.some((d) => d.name.getText() === n.text)),
  )
}
const names = (n, list) =>
  ts.isIdentifier(n) &&
  list.includes(n.text) &&
  !(
    ts.isPropertyAccessExpression(n.parent) &&
    n.parent.name === n &&
    !/^(window|globalThis|self)$/.test(n.parent.expression.getText())
  ) &&
  !ts.isPropertyAssignment(n.parent) &&
  !ts.isPropertySignatureDeclaration(n.parent) &&
  !ts.isMethodSignatureDeclaration(n.parent) &&
  !ts.isParameterDeclaration(n.parent)
/** The functions that may make something at the top of a file, because what they make never changes. They are written in core/src/define, in server/src/store/db and in sheet/src/values/define-function.ts, and nowhere else. */
const makers =
  /^(define(Edit|EditLike|Inverse|Function|FolderEdit|States|Table|Type)|reads|readsParts|part|writes|finds|makes|undoes|personOnly|needsPerson|record|nonEmpty|someOf|lastingId|counting|listOf|told|oneBy|named|byDefault|turnedInto|madeFirst|address|isAddress|lastingText|lastingNumber|trusted|taking|giving|word|forms|lazy|createContext|sql|given|defineTogether)$/
const camel = (s) => s.replace(/-(\w)/g, (_, c) => c.toUpperCase())

/** Whether something runs each time a component draws, also inside a list function or in a small function that the drawing calls. */
const nameOfFunction = (f) =>
  (ts.isFunctionDeclaration(f) ? f.name : ts.isVariableDeclaration(f.parent) ? f.parent.name : undefined)?.getText()
const enclosing = (n) => {
  let up = n.parent
  while (up && !ts.isFunctionLike(up)) up = up.parent
  return up
}
function whileDrawing(n, known = new Set()) {
  const f = enclosing(n)
  if (f === undefined || known.has(f)) return false
  const name = nameOfFunction(f)
  if (name !== undefined && /^([A-Z]|use[A-Z])/.test(name) && !enclosing(f)) return true
  const { parent } = f
  if (
    ts.isCallExpression(parent) &&
    ts.isPropertyAccessExpression(parent.expression) &&
    /^(map|flatMap|filter|find|findIndex|findLast|some|every|reduce|sort|toSorted|forEach)$/.test(
      parent.expression.name.text,
    )
  )
    return whileDrawing(parent, known)
  const home = enclosing(f)
  if (name === undefined || home === undefined) return false
  known.add(f)
  return inside(
    home,
    (x) =>
      ts.isCallExpression(x) && ts.isIdentifier(x.expression) && x.expression.text === name && whileDrawing(x, known),
  )
}
const rootOf = (x) => {
  let at = bare(x)
  while (ts.isPropertyAccessExpression(at) || ts.isElementAccessExpression(at) || ts.isCallExpression(at))
    at = bare(at.expression)
  return at
}
const isView = (x) => ts.isIdentifier(x) && /^(view|writer|deck|book|doc)$/.test(x.text)

/** Something with a licence, such as a typeface, must keep its notice. */
const licence = /^\/\*![\s\S]*SPDX-License-Identifier: [\w.-]+[\s\S]*\*\/$/

export const rules = [
  {
    id: 'no-type-escape',
    stops: 'Switching the types off',
    visit: (n, { file }) =>
      n.kind === K.AnyKeyword
        ? 'Do not use any. Use unknown and read it with a schema'
        : (ts.isAsExpression(n) && n.type.getText() !== 'const') || ts.isTypeAssertion(n)
          ? 'Do not cast. Read outside data with a schema, or fix the type where it is made'
          : ts.isNonNullExpression(n)
            ? 'Do not use !. Handle the missing case'
            : ts.isTypePredicateNode(n) &&
                !(ts.isCallExpression(n.parent.parent) && said(n.parent.parent.expression) === 'Schema.declare')
              ? 'Do not write your own type guard. Check a kind field, or use a schema'
              : names(n, ['eval']) ||
                  ((ts.isCallExpression(n) || ts.isNewExpression(n)) &&
                    /^(globalThis\.|window\.|self\.)?Function$/.test(said(n.expression)))
                ? 'Code is never made out of text. No check can see what it does'
                : (ts.isPropertyAccessExpression(n) || ts.isElementAccessExpression(n)) &&
                    said(n).endsWith('.constructor')
                  ? 'This reaches what made a value, past every check on its name. Import what you need'
                  : calls(n, 'JSON.parse') &&
                      !(
                        ts.isCallExpression(n.parent) &&
                        /^(readAs|Schema\.(decodeUnknown\w+|is)\(.*\))$/s.test(said(n.parent.expression))
                      )
                    ? 'This could be anything. Pass it straight to a schema'
                    : ts.isCallExpression(n) &&
                        ts.isPropertyAccessExpression(n.expression) &&
                        n.expression.name.text === 'brand' &&
                        file !== 'packages/core/src/define/ids.ts'
                      ? 'Only core/define/ids.ts makes new kinds of ID'
                      : undefined,
    each: (source) =>
      comments(source)
        .filter((c) => /@ts-(ignore|expect-error|nocheck)|(eslint|oxlint)-disable/.test(c.text))
        .map((c) => ({ at: c.at, message: 'Do not silence the checker. Ask for an exception in exceptions.json' })),
    wrong: [
      'export const f = (x: unknown) => (x as string).length',
      'export const f = (x: string[]) => x[0]!',
      'export const f = (x: any) => x',
      'export const f = (x: unknown): x is string => true',
      '// @ts-expect-error\nexport const a: number = "x"',
      'export const f = (s: string): number => JSON.parse(s)',
      "export const Smuggled = Address.brand<'lasting'>()",
      "export const f = () => new Function('return 1')()",
      "export const f = () => eval('1')",
      'export const f = (x: Date) => x.constructor',
    ],
    right: [
      'export const f = (x: string) => x.length',
      'export const kinds = ["a", "b"] as const',
      'export const f = (s: string) => readAs(Sheet, JSON.parse(s))',
      'export const f = (s: string) => Schema.decodeUnknownSync(Sheet)(JSON.parse(s))',
      'export const Handle = Schema.declare((x): x is Held => x instanceof Held)',
      "export const help = 'We never write @ts-expect-error'",
    ],
  },
  {
    id: 'sound-types',
    stops: 'Types that the compiler accepts and that are not true',
    visit: (n, { file }) => {
      const list = (t) =>
          t &&
          (ts.isArrayTypeNode(t) ||
            ts.isTupleTypeNode(t) ||
            (ts.isTypeReferenceNode(t) && /^(Array|Map|Set)$/.test(t.typeName.getText()))) &&
          !(ts.isTypeOperatorNode(t.parent) && t.parent.operator === K.ReadonlyKeyword),
        has = (kind, x = n) => x.modifiers?.some((m) => m.kind === kind)
      for (let up = n.parent; up; up = up.parent) if (has(K.DeclareKeyword, up)) return
      if (ts.isMethodSignatureDeclaration(n))
        return `Write it as a field: readonly ${n.name.getText()}: (...) => ... Then TypeScript checks what goes in as well as what comes out`
      if (
        (ts.isPropertySignatureDeclaration(n) && !has(K.ReadonlyKeyword)) ||
        (ts.isIndexSignatureDeclaration(n) && !has(K.ReadonlyKeyword)) ||
        (ts.isMappedTypeNode(n) && n.readonlyToken === undefined && !ts.isIndexedAccessTypeNode(n.parent))
      )
        return 'Say readonly. Without it, a value that is readonly elsewhere can be changed through this type'
      if (ts.isPropertyDeclaration(n) && !ts.isPrivateIdentifier(n.name) && !has(K.ReadonlyKeyword))
        return 'Others can change this field. Say readonly, or keep it to yourself with #'
      if (list(n) && !/\.hot\.ts$/.test(file)) {
        let up = n.parent
        while (
          ts.isUnionTypeNode(up) ||
          ts.isIntersectionTypeNode(up) ||
          ts.isParenthesizedTypeNode(up) ||
          ts.isTypeOperatorNode(up) ||
          ts.isTypeReferenceNode(up) ||
          ts.isArrayTypeNode(up) ||
          ts.isTupleTypeNode(up) ||
          ts.isNamedTupleMember(up) ||
          ts.isOptionalTypeNode(up) ||
          ts.isRestTypeNode(up)
        )
          up = up.parent
        if (
          ts.isPropertySignatureDeclaration(up) ||
          (ts.isParameterDeclaration(up) && !up.dotDotDotToken) ||
          ts.isTypeAliasDeclaration(up) ||
          (ts.isPropertyDeclaration(up) && !ts.isPrivateIdentifier(up.name))
        )
          return 'Say readonly, ReadonlyMap or ReadonlySet. A list that others may add to can end up holding something else than its type says'
      }
      // TypeScript lets a method take less than its type says. A private part, and no child classes, leave nobody who could write such a method.
      if (ts.isClassDeclaration(n) || ts.isClassExpression(n)) {
        const up = n.heritageClauses?.find((h) => h.token === K.ExtendsKeyword)?.types[0]?.expression,
          parent = up?.getText()
        if (parent?.includes('TaggedError') && !isToldError(n, up))
          return "Write class Own extends Schema.TaggedError<Own>()('Own', { message: Schema.String }) {}, with Schema from effect, its own name twice, and nothing in the class"
        if (parent !== undefined && parent !== 'Error' && !isToldError(n, up))
          return 'A child class may take less than its parent promises, and TypeScript does not notice. Hold the other object in a field, and use it'
        if (
          parent === undefined &&
          n.members.some((m) => ts.isMethodDeclaration(m) && !m.name.getText().startsWith('#')) &&
          !n.members.some((m) => m.name && ts.isPrivateIdentifier(m.name))
        )
          return 'Anything with the same methods passes for this class. Keep its state in a # field, or write plain functions'
      }
      if (
        ts.isMethodDeclaration(n) &&
        (ts.isClassDeclaration(n.parent) || ts.isClassExpression(n.parent)) &&
        !ts.isPrivateIdentifier(n.name)
      ) {
        const own = n.parent.typeParameters?.map((t) => t.name.text) ?? []
        if (n.parameters.some((x) => x.type && inside(x.type, (t) => ts.isIdentifier(t) && own.includes(t.text))))
          return `Write it as a field: readonly ${n.name.getText()} = (...) => ... As a method it would also accept what this ${own.join(', ')} is not`
      }
      if (
        (ts.isFunctionDeclaration(n) || ts.isMethodDeclaration(n) || ts.isConstructorDeclaration(n)) &&
        !n.body &&
        !has(K.AbstractKeyword) &&
        !has(K.DeclareKeyword)
      )
        return 'One signature only. TypeScript does not check that the body keeps several. Take a union, or write two functions'
      if (
        (ts.isVariableStatement(n) ||
          ts.isFunctionDeclaration(n) ||
          ts.isClassDeclaration(n) ||
          ts.isModuleDeclaration(n)) &&
        has(K.DeclareKeyword)
      )
        return 'This says that something exists, and nothing proves it. Import the real thing'
    },
    at: 'packages/sheet/src/model/x.ts',
    wrong: [
      'export interface A { read(x: string): number }',
      'export interface A { value: number }',
      'export type A = { [name: string]: number }',
      'export class A { count = 0 }',
      'export interface A { readonly rows: number[] }',
      'export const f = (rows: number[]) => rows.length',
      'export type Rows = Map<string, number>',
      'export function f(x: string): string\nexport function f(x: number): number\nexport function f(x: string | number) { return x }',
      'export interface A { readonly rows: ReadonlyArray<number[]> }',
      'export const f = (rows: ReadonlyMap<string, number[]>) => rows.size',
      'export type Row = readonly [string, number[]]',
      'export interface A { readonly later: Promise<number[]> }',
      'declare const settings: { readonly rate: number }\nexport const a = settings',
      'declare global { interface Window { readonly a: 1 } }\nexport const a = 1',
      'export class Painter { paint(s: { readonly name: string }) { return s.name.length } }',
      'export class Box<T> { #x: T; constructor(x: T) { this.#x = x } put(x: T) { this.#x = x } }',
      'export class B extends A { #x = 0; next() { return ++this.#x } }',
      "import { Schema } from 'effect'\nexport class Lost extends Schema.TaggedError<Lost>()('Gone', { message: Schema.String }) {}",
      "import { Schema } from 'effect'\nexport class Lost extends Schema.TaggedError<Gone>()('Lost', { message: Schema.String }) {}",
      "import { Schema } from 'effect'\nexport class Lost extends Schema.TaggedError<Lost>()('Lost', { message: Schema.String }) { toString() { return 'x' } }",
      "import { Schema } from 'effect'\nexport class Lost extends Schema.TaggedError<Lost>()('Lost', fields) {}",
      "import { Schema } from './errors.ts'\nexport class Lost extends Schema.TaggedError<Lost>()('Lost', { message: Schema.String }) {}",
      "import { Data } from 'effect'\nexport class Lost extends Data.TaggedError('Lost')<{ readonly message: string }> {}",
      "import { Schema } from 'effect'\nexport class Row extends Schema.Class<Row>('Row')({ name: Schema.String }) {}",
      'export class Holder { #id = 1; readonly rows: number[] = [] }',
      'export class Holder { #id = 1; readonly prices: Map<string, number> = new Map() }',
    ],
    right: [
      'export class Box<T> { #x: T; constructor(x: T) { this.#x = x } readonly put = (x: T): void => { this.#x = x } }',
      'export class Refused extends Error { readonly code = 1 }',
      "import { Schema } from 'effect'\nexport class Lost extends Schema.TaggedError<Lost>()('Lost', { message: Schema.String }) {}",
      'export interface A { readonly read: (x: string) => number; readonly rows: readonly number[] }',
      'export class A { #count = 0; next() { return ++this.#count } }',
      'export class Holder { readonly #rows: number[] = []; count() { return this.#rows.length } }',
      'export const f = (rows: readonly number[]) => { const out: number[] = []; for (const r of rows) out.push(r); return out.length }',
      'export type Names = { readonly [name: string]: number }',
      'export interface A { readonly rows: ReadonlyMap<string, readonly number[]>; readonly make: () => number[] }',
    ],
  },
  {
    id: 'import-map',
    stops: 'Packages reaching sideways or upwards',
    visit: (n, { file, permitted }) => {
      if (ts.isCallExpression(n) && n.expression.kind === K.ImportKeyword && !isText(n.arguments[0]))
        return 'Write the path out, so every tool can see what is loaded'
      if (names(n, ['require', 'createRequire'])) return 'Use import, so every tool can see what is loaded'
      const what = importedFrom(n)
      if (what === undefined) return
      if (
        what.startsWith('.')
          ? !/^\.\.?(\/\.\.)*(\/[a-z0-9-]+)*\/[a-zA-Z0-9.-]+$/.test(what)
          : !/^(node:|cloudflare:|virtual:)?@?[a-zA-Z0-9]/.test(what) || /\/\/|\/\.|%/.test(what)
      )
        return 'Write the shortest path to the file, with one / between two names. Another spelling reaches the same file and hides which one it is'
      if (what.startsWith('.') && !realFile(what))
        return 'Write the real name of the file, with .ts or .tsx. Another ending reaches the same file and hides which one it is'
      const to = /^@office\/([\w-]+)/.exec(what)?.[1],
        from = owner(file),
        door = /^@office\/[\w-]+\/(.+)$/.exec(what)?.[1],
        at = find(file)
      if (to !== undefined && to === from && !at?.loose)
        return 'Import the file itself. The name of the own package goes around the order of the folders'
      if (
        what.startsWith('.') &&
        at &&
        owner(resolve(file, what)) !== from &&
        !(from === 'checks' && permitted?.has(what))
      )
        return `Do not reach into another package by path. Import @office/${owner(resolve(file, what))}, which offers only what it promises`
      if (door && !(door === 'editor' || (door === 'write' && to === 'ooxml')))
        return `Import @office/${to}. What is inside it may change at any time`
      if (door === 'editor' && at?.runs !== 'browser' && !at?.loose && !isEditor(file))
        return `Only code that runs in the browser may import an editor. Import @office/${to}`
      if (door === 'editor' && to !== 'draw' && from === 'react' && !ts.isCallExpression(n))
        return `Load an editor only when someone opens such a file: lazy(() => import('${what}'))`
      if (door === 'write' && !at?.parts && !at?.loose)
        return 'Only file/ and charts/ build parts of an Office file. Change the model, and they will write it'
      if (to && from !== 'checks' && to !== from && rank(to) < 0) return `${to} is not a package in the register`
      if (to && from !== 'checks' && to !== from && rank(to) >= rank(from))
        return `${from} cannot import ${to}, not even a type. Move the shared code down to draw or core, or pass it in`
    },
    at: 'packages/sheet/src/model/rows.ts',
    wrong: [
      "import { slide } from '@office/deck'\nexport const a = slide",
      "import type { Slide } from '@office/deck'\nexport type A = Slide",
      "export { slide } from '@office/deck'",
      "export const a = () => import('@office/server')",
      "export type A = import('@office/deck').Slide",
      "import { slide } from '../../../deck/src/model/slide.ts'\nexport const a = slide",
      "import { path } from '@office/draw/src/layout/path.ts'\nexport const a = path",
      "import { filePart } from '@office/ooxml/write'\nexport const a = filePart",
      "import { board } from '@office/whiteboard'\nexport const a = board",
      'export const load = (name: string) => import(name)',
      "const go = require('node:fs')\nexport const a = go",
      "import { rows } from '@office/sheet'\nexport const a = rows",
      "import { rows } from '#rows'\nexport const a = rows",
      ['packages/server/src/http/edit.ts', "import { changes } from '../store/change.js'\nexport const a = changes"],
      ['packages/server/src/http/edit.ts', "import { changes } from '../store/change'\nexport const a = changes"],
      ['packages/server/src/actions/edit.ts', "import { Grid } from '@office/sheet/editor'\nexport const a = Grid"],
      ['packages/react/src/workspace/tabs.tsx', "import { Grid } from '@office/sheet/editor'\nexport const a = Grid"],
    ],
    right: [
      "import { draw } from '@office/draw'\nexport const a = draw",
      "import { rows } from './rows.ts'\nexport const a = rows",
      ['packages/sheet/src/file/cells.ts', "import { filePart } from '@office/ooxml/write'\nexport const a = filePart"],
      ['packages/sheet/src/editor/grid.tsx', "import { Caret } from '@office/draw/editor'\nexport const a = Caret"],
      [
        'packages/react/src/workspace/tabs.tsx',
        "import { lazy } from 'react'\nexport const Sheet = lazy(() => import('@office/sheet/editor'))",
      ],
      ['packages/react/src/workspace/tabs.tsx', "import { Press } from '@office/draw/editor'\nexport const a = Press"],
    ],
  },
  {
    id: 'known-place',
    stops: 'Files whose path does not say what they are',
    visit: (n, { file, engine }) => (ts.isSourceFile(n) && engine === undefined ? judgePath(file) : undefined),
    wrong: [
      ['packages/sheet/src/utils.ts', ''],
      ['packages/sheet/src/model/helpers.ts', ''],
      ['packages/sheet/src/edits/insert-rows.ts', ''],
      ['packages/sheet/src/pricing/discount.ts', ''],
      ['packages/sheet/NOTES.md', ''],
      ['packages/server/src/actions/index.ts', ''],
      ['packages/whiteboard/src/model/notes.ts', ''],
      ['packages/whiteboard/src/public.ts', ''],
      ['packages/whiteboard/src/public.docs.ts', ''],
      ['packages/whiteboard/README.md', ''],
    ],
    right: [
      ['packages/sheet/src/edits/rows/note.cases.ts', ''],
      ['packages/sheet/README.md', ''],
      ['packages/draw/src/layout/glyphs.hot.ts', ''],
      ['packages/server/src/access/open.ts', ''],
    ],
  },
  {
    id: 'folder-order',
    stops: 'Folders inside a package reaching the wrong way',
    visit: (n, { file, found }) => {
      const what = importedFrom(n),
        from = find(file)
      if (what === undefined || !from || isTest(file)) return
      const there = found?.(what) ?? (what.startsWith('.') ? resolve(file, what) : undefined)
      if (there === undefined || owner(there) !== owner(file)) return
      const to = find(there)
      if (to?.runs === 'browser' && engines.has(owner(file)) && from.runs !== 'browser' && !isEditor(file))
        return 'This also runs on the server, so it cannot bring in a part of the editor. Only editor/public.ts offers those'
      if (from.uses === 'all') return
      if (!to || to.folder === from.folder || from.uses.includes(to.folder)) return
      return `${from.folder} cannot use ${to.folder}. It may use: ${from.uses.join(', ') || 'nothing else in this package'}. Move what both need to ${from.uses[0] ?? 'the package below'}`
    },
    wrong: [
      [
        'packages/sheet/src/edits/rows/insert-rows.ts',
        "import { grid } from '../../layout/grid.ts'\nexport const insertRows = defineEdit({ grid })",
      ],
      ['packages/sheet/src/editor/grid.tsx', "import { read } from '../file/cells.ts'\nexport const a = read"],
      ['packages/server/src/http/edit.ts', "import { changes } from '../store/change.ts'\nexport const a = changes"],
      ['packages/server/src/http/edit.ts', "import { changes } from '../store/change.js'\nexport const a = changes"],
      [
        'packages/sheet/src/editor/states/typing.ts',
        "import { Grid } from '../grid.tsx'\nexport const typing = defineStates({ Grid })",
      ],
      ['packages/sheet/src/public.ts', "export { Grid } from './editor/grid.tsx'"],
      [
        'packages/server/src/actions/edit.ts',
        "import { pool } from '../store/db/pool.ts'\nexport const edit = () => pool",
      ],
    ],
    right: [
      ['packages/sheet/src/editor/grid.tsx', "import { lines } from '../layout/lines.ts'\nexport const a = lines"],
      ['packages/sheet/src/editor/public.ts', "export { Grid } from './grid.tsx'"],
      [
        'packages/sheet/src/formulas/maths/sum.ts',
        "import { amount } from '../../model/value.ts'\nexport const sum = defineFunction({ name: 'SUM', amount })",
      ],
      [
        'packages/server/src/store/together/delete-folder.ts',
        "import { inOne } from '../db/transaction.ts'\nimport { folder } from '../folder.ts'\nexport const deleteFolder = () => inOne(folder)",
      ],
    ],
  },
  {
    id: 'no-comments',
    stops: 'Excuses and instructions that nothing enforces',
    each: (source, { file }) =>
      comments(source)
        .filter((c) => !(c.at === 0 && licence.test(c.text)))
        .map((c) => ({
          at: c.at,
          message:
            'No comments. Say it with a name. If it explains a surprise in Excel or a browser, add a case that shows it. If it excuses a quick fix, fix the cause',
        })),
    wrong: [
      '// Excel does this too\nexport const a = 1',
      'export const a = 1 // do not remove',
      '/* old way\nexport const b = 2 */\nexport const a = 1',
      '/** Adds rows */\nexport const a = 1',
      ['packages/react/src/workspace/tabs.tsx', 'export const A = () => <p>{/* hidden for now */}</p>'],
      ['packages/react/src/public.ts', "/** FIXME: this one is wrong */\nexport { Tabs } from './workspace/tabs.tsx'"],
      [
        'packages/react/src/public.ts',
        "/** We tried three ways to do this.\n * Do not change it. */\nexport { Tabs } from './workspace/tabs.tsx'",
      ],
      ['packages/sheet/src/edits/rows/note.cases.ts', '// flaky on Tuesdays\nexport const a = 1'],
    ],
    right: [
      "export const address = 'https://example.com/a' + `//${1}` + '/* text */'",
      'export const pattern = /\\/\\/.*/',
      ['packages/react/src/workspace/tabs.tsx', 'export const A = () => <p>See https://example.com // today</p>'],
      [
        'packages/react/src/public.docs.ts',
        "export const docs = { Tabs: 'Shows the open files beside your chat.' } as const",
      ],
      '/*! The Inter typeface. SPDX-License-Identifier: OFL-1.1 */\nexport const a = 1',
    ],
  },
  {
    id: 'repeatable-engine',
    stops: 'Results that differ between computers or replays',
    visit: (n, context) => {
      if (!isEngine(context)) return
      const local =
        /^(toLocale\w+|localeCompare|getTimezoneOffset|toDateString|toTimeString|(get|set)(Year|FullYear|Month|Date|Day|Hours|Minutes|Seconds|Milliseconds))$/
      const clock = 'Engines must give the same result every time. Take the time or the random number from context',
        language = "This depends on the computer's language or time zone. Use the functions in draw/locale"
      if (ts.isPropertyAccessExpression(n)) {
        const whole = said(n)
        if (/^(Date\.now|Math\.random|performance\.now|crypto\.(randomUUID|getRandomValues))$/.test(whole)) return clock
        if (whole === 'Date.parse') return language
        if (/^Math\.(?!(abs|ceil|floor|round|trunc|sign|min|max|sqrt|imul|clz32|fround|PI|E)$)\w+$/.test(whole))
          return 'Browsers may differ in the last digit. Use core/maths'
        if (local.test(n.name.text)) return language
      }
      if (
        (ts.isElementAccessExpression(n) && isText(n.argumentExpression) && local.test(n.argumentExpression.text)) ||
        (ts.isBindingElement(n) && local.test((n.propertyName ?? n.name)?.text ?? ''))
      )
        return language
      if ((ts.isNewExpression(n) && said(n.expression) === 'Date' && n.arguments?.length !== 1) || calls(n, 'Date'))
        return clock
      if (
        ts.isNewExpression(n) &&
        said(n.expression) === 'Date' &&
        n.arguments?.some((a) => isText(a) || ts.isTemplateExpression(a))
      )
        return language
      if (names(n, ['Intl'])) return language
      if (names(n, ['Temporal'])) return clock
      // Taking a part out, or giving the whole thing another name, hides it from every line above.
      if (names(n, ['globalThis', 'global', 'self', 'window', 'Reflect']))
        return 'An engine has no page and no shared world. Name what you need, or take it from context'
      if (
        names(n, ['Date', 'Math', 'performance', 'crypto']) &&
        !(
          ts.isPropertyAccessExpression(n.parent) ||
          ((ts.isNewExpression(n.parent) || ts.isCallExpression(n.parent)) && n.parent.expression === n) ||
          ts.isTypeReferenceNode(n.parent) ||
          (ts.isBinaryExpression(n.parent) && n.parent.operatorToken.kind === K.InstanceOfKeyword)
        )
      )
        return 'Use it by its full name, such as Math.max, so this check can see what is used'
      if (n.kind === K.AsteriskAsteriskToken || n.kind === K.AsteriskAsteriskEqualsToken)
        return 'Browsers may differ in the last digit. Use core/maths'
    },
    at: 'packages/sheet/src/model/x.ts',
    wrong: [
      'export const f = () => Date.now()',
      'const now = Date.now\nexport const f = () => now()',
      'export const f = () => new Date()',
      'export const f = () => new Date(2026, 0, 1)',
      'export const f = (a: string, b: string) => a.localeCompare(b)',
      'export const f = () => Math.pow(2, 3)',
      'export const f = (x: number) => x ** 0.5',
      'export const f = (x: number) => Math.sin(x)',
      'export const f = (d: Date) => d.getHours()',
      'export const f = () => new Intl.Collator()',
      'const { now } = Date\nexport const f = () => now()',
      'const { pow } = Math\nexport const f = () => pow(2, 3)',
      'const M = Math\nexport const f = () => M.sin(2)',
      'export const f = (x: number) => { x **= 0.5; return x }',
      'export const f = (d: Date) => d.toDateString()',
      'export const f = () => globalThis.Date.now()',
      'export const f = () => Math["random"]()',
      "export const f = () => Reflect.get(Math, 'random')",
      'export const f = (go: (m: typeof Math) => number) => go(Math)',
      "export const f = () => new Date('12/18/2026')",
      'export const f = (s: string) => Date.parse(s)',
      'export const f = () => Temporal.Now.instant()',
      "export const f = (d: Date) => d['getHours']()",
      'export const f = (d: Date) => { const { getHours: h } = d; return h }',
    ],
    right: [
      'export const f = (x: unknown) => x instanceof Date',
      'export const f = (now: number) => new Date(now)',
      'export const f = (x: number) => Math.max(Math.floor(x), 0)',
    ],
  },
  {
    id: 'no-shared-state',
    stops: 'One open file leaking into another',
    // It lists what is safe to keep for good, and refuses the rest. A list of what is dangerous was always one case short.
    visit: (n, context) => {
      if (
        (!isEngine(context) && !isPage(context) && find(context.file)?.runs !== 'server') ||
        /^packages\/core\/src\/define\//.test(context.file)
      )
        return
      // "readonly" on the outside says nothing about a list inside it.
      const open = (type) =>
        type &&
        inside(
          type,
          (t) =>
            ((ts.isArrayTypeNode(t) || ts.isTupleTypeNode(t)) &&
              !(ts.isTypeOperatorNode(t.parent) && t.parent.operator === K.ReadonlyKeyword)) ||
            (ts.isTypeReferenceNode(t) &&
              /^(Map|Set|Weak\w+|Date|\w*Array|\w*Buffer|DataView)$/.test(t.typeName.getText()) &&
              !/^Readonly/.test(t.typeName.getText())),
        )
      const shared =
        "This is shared by every open file and every customer. Keep it on the file's own state. If it never changes, write readonly, ReadonlyMap or ReadonlySet as its type, right here. A pattern with g or y belongs inside the function that uses it"
      if (ts.isPropertyDeclaration(n) && n.modifiers?.some((m) => m.kind === K.StaticKeyword)) return shared
      if (
        !ts.isVariableStatement(n) ||
        !ts.isSourceFile(n.parent) ||
        n.modifiers?.some((m) => m.kind === K.DeclareKeyword)
      )
        return
      if ((n.declarationList.flags & ts.NodeFlags.Const) === 0) return shared
      const plain = (x) =>
        ts.isArrayLiteralExpression(x)
          ? x.elements.every(safe)
          : ts.isObjectLiteralExpression(x) &&
            x.properties.every(
              (p) =>
                ts.isShorthandPropertyAssignment(p) ||
                ts.isMethodDeclaration(p) ||
                (ts.isPropertyAssignment(p) && safe(p.initializer)) ||
                (ts.isSpreadAssignment(p) && safe(p.expression)),
            )
      // A maker is one by where it comes from, not by its name. And what is handed to it is looked at as well.
      const top = n.parent,
        home = /^packages\/(core\/src\/define\/|server\/src\/store\/db\/|sheet\/src\/values\/define-function\.ts$)/,
        from = (name) => {
          for (const s of top.statements) {
            if (
              (ts.isFunctionDeclaration(s) && s.name?.text === name) ||
              (ts.isVariableStatement(s) && s.declarationList.declarations.some((d) => d.name.getText() === name))
            )
              return home.test(context.file) ? name : undefined
            const taken =
              ts.isImportDeclaration(s) &&
              s.importClause?.namedBindings &&
              ts.isNamedImports(s.importClause.namedBindings)
                ? s.importClause.namedBindings.elements.find((e) => e.name.text === name)
                : undefined
            if (taken)
              return (taken.propertyName ?? taken.name).text === name &&
                (/^(@office\/core|react|effect|drizzle-orm)$/.test(s.moduleSpecifier.text) ||
                  home.test(resolve(context.file, s.moduleSpecifier.text)))
                ? name
                : undefined
          }
          return name
        }
      const isMaker = (f) =>
        ts.isIdentifier(f)
          ? makers.test(f.text) && from(f.text) !== undefined
          : ts.isPropertyAccessExpression(f) &&
            ((f.expression.getText() === 'Schema' &&
              from('Schema') !== undefined &&
              !/^((de|en)code(?!To$)|is$)/.test(f.name.text)) ||
              f.getText() === 'Object.freeze')
      // Struct.map gives a new object, so it is safe only when a schema takes it at once.
      const mapped = (x, taker) =>
        ts.isCallExpression(x) &&
        said(x.expression) === 'Struct.map' &&
        from('Struct') !== undefined &&
        /^(taking|giving|record|told|Schema\.Struct)$/.test(said(taker)) &&
        isMaker(taker) &&
        x.arguments.every(safe)
      const made = (x) =>
        ts.isCallExpression(x) &&
        x.arguments.every((one) => safe(one) || mapped(one, x.expression)) &&
        (isMaker(x.expression) ||
          (ts.isPropertyAccessExpression(x.expression) &&
            /^\w+(\.\w+)*$/.test(said(x.expression.expression)) &&
            /^(check|annotate|annotateKey|pipe)$/.test(x.expression.name.text)) ||
          ((ts.isCallExpression(x.expression) ||
            (ts.isPropertyAccessExpression(x.expression) && ts.isCallExpression(x.expression.expression))) &&
            made(ts.isCallExpression(x.expression) ? x.expression : x.expression.expression)))
      // One ID, read from a fixed text. What a schema makes of a list or an object could still be changed.
      const parsed = (x) =>
        ts.isCallExpression(x) &&
        /^Schema\.decode(Unknown)?Sync\([A-Z]\w*\)$/.test(said(x.expression)) &&
        x.arguments.length === 1 &&
        (isText(x.arguments[0]) || ts.isNumericLiteral(x.arguments[0]))
      // A pattern with g or y remembers where it stopped.
      const calm = (x) =>
        ts.isNewExpression(x) &&
        x.expression.getText() === 'RegExp' &&
        (x.arguments ?? []).every(safe) &&
        (x.arguments?.[1] === undefined || (ts.isStringLiteral(x.arguments[1]) && !/[gy]/.test(x.arguments[1].text)))
      const safe = (x) =>
        !x ||
        calm(x) ||
        ts.isArrowFunction(x) ||
        ts.isFunctionExpression(x) ||
        (ts.isRegularExpressionLiteral(x) && !/\/[a-z]*[gy][a-z]*$/.test(x.text)) ||
        (ts.isLiteralExpression(x) && !ts.isRegularExpressionLiteral(x)) ||
        (ts.isTemplateExpression(x) && x.templateSpans.every((s) => safe(s.expression))) ||
        (ts.isTaggedTemplateExpression(x) &&
          (isMaker(x.tag) || x.tag.getText() === 'String.raw') &&
          (!ts.isTemplateExpression(x.template) || x.template.templateSpans.every((s) => safe(s.expression)))) ||
        ts.isIdentifier(x) ||
        (ts.isPropertyAccessExpression(x) && safe(x.expression)) ||
        parsed(x) ||
        (ts.isSpreadElement(x) && safe(x.expression)) ||
        ts.isJsxElement(x) ||
        ts.isJsxSelfClosingElement(x) ||
        [K.TrueKeyword, K.FalseKeyword, K.NullKeyword].includes(x.kind) ||
        (ts.isPrefixUnaryExpression(x) && safe(x.operand)) ||
        (ts.isAsExpression(x) && x.type.getText() === 'const' && plain(x.expression)) ||
        (ts.isBinaryExpression(x) && safe(x.left) && safe(x.right)) ||
        plain(x) ||
        made(x)
      // "as const" and "ReadonlyMap" say what may be done with the outside. What is inside is looked at too.
      const kept = (d) => {
        const x = d.initializer,
          type = d.type?.getText() ?? ''
        if (x && !ts.isFunctionLike(x) && open(d.type)) return false
        if (x && ts.isAsExpression(x) && x.type.getText() === 'const') return plain(x.expression)
        if (x && ts.isNewExpression(x) && /^Readonly(Map|Set)</.test(type)) return true
        return plain(x ?? d)
          ? /^(readonly |Readonly(Array|Record)?<)/.test(type) ||
              (d.type !== undefined &&
                ts.isTypeLiteralNode(d.type) &&
                d.type.members.every((m) => m.modifiers?.some((k) => k.kind === K.ReadonlyKeyword)))
          : safe(x)
      }
      return n.declarationList.declarations.some((d) => !kept(d)) ? shared : undefined
    },
    at: 'packages/sheet/src/model/x.ts',
    wrong: [
      'let last = 0\nexport const f = () => ++last',
      "const unit = new RegExp('a', 'g')\nexport const f = (text: string) => unit.test(text)",
      "const flags = 'g'\nconst unit = new RegExp('a', flags)\nexport const f = (text: string) => unit.test(text)",
      'const unit = new RegExp(/a/g)\nexport const f = (text: string) => unit.test(text)',
      'const seen = new Map<string, number>()\nexport const f = (k: string) => seen.get(k)',
      'const cache: Record<string, number> = {}\nexport const price = (cell: string, read: () => number) => cache[cell] ??= read()',
      'const list: number[] = []\nexport const f = (n: number) => list.push(n)',
      'export class Prices { static known = new Map<string, number>() }',
      'const make = () => new Map<string, number>()\nconst leaked = make()\nexport const f = () => leaked',
      [
        'packages/server/src/live/room.ts',
        'const open = new Set<string>()\nexport const f = (id: string) => open.add(id)',
      ],
      'const cache = Object.freeze({ prices: new Map<string, number>() })\nexport const f = (k: string) => cache.prices.get(k)',
      'const cache: Readonly<{ m: Map<string, number> }> = { m: new Map() }\nexport const f = () => cache.m',
      'const cache = { m: new Map<string, number>() } as const\nexport const f = () => cache.m',
      'const leaked = defineCache()\nexport const f = () => leaked',
      'const record = <T>(x: T) => x\nexport const cache = record(new Map<string, number>())',
      'const record = () => new Map<string, number>()\nexport const cache = record()',
      "import { makeCache as record } from './rows.ts'\nexport const cache = record()",
      "import { record } from './rows.ts'\nexport const cache = record()",
      "import { createContext } from 'react'\nexport const Leaked = createContext(new Map<string, number>())",
      "import { Schema } from 'effect'\nexport const Name = Schema.Literal({ seen: new Set<string>() })",
      "import { Struct } from 'effect'\nexport const fields = Struct.map(Row.fields, Schema.optional)",
      "import { Schema, Struct } from 'effect'\nexport const Row = Schema.Struct(Struct.map({ a: makeCache() }, Schema.optional))",
      "import { Struct } from './rows.ts'\nexport const Row = Schema.Struct(Struct.map(Rows.fields, Schema.optional))",
      "import { Schema } from 'effect'\nexport const Name = Schema.String.pipe(Schema.decodeTo(makeCache()))",
      'const read = Schema.decodeUnknownSync(Rows)\nconst rows = Schema.decodeSync(Rows)([])\nexport const f = () => rows',
      'const digits = /\\d+/g\nexport const f = (s: string) => digits.test(s)',
      'const word = /\\w+/iy\nexport const f = (s: string) => word.exec(s)',
      'const leaked = (() => new Map<string, number>())()\nexport const f = () => leaked',
      'const inside: ReadonlyMap<string, Map<string, number>> = new Map([["a", new Map()]])\nexport const f = () => inside',
      'const cache: ReadonlyMap<string, number[]> = new Map([["A1", []]])\nexport const price = (n: number) => { const all = cache.get("A1"); all?.push(n); return all?.[0] }',
      'const cache: Readonly<Record<string, number[]>> = { a: [] }\nexport const f = (n: number) => cache.a?.push(n)',
      'const cache: { readonly a: number[] } = { a: [] }\nexport const f = (n: number) => cache.a.push(n)',
      'const bytes: ReadonlyMap<string, Uint8Array> = new Map([["a", none]])\nexport const f = () => bytes',
      'const lists: readonly (readonly [string, number[]])[] = [["a", []]]\nexport const f = () => lists',
      'const shared = { m: new Map<string, number>() }.m\nexport const f = (k: string) => shared.get(k)',
      'const many = { list: [new Map()] }.list[0]\nexport const f = () => many',
      'const said = `${counter.next()}`\nexport const f = () => said',
      'const rows = Schema.decodeUnknownSync(Rows)([])\nexport const f = () => rows',
      'const sizes: { a: number } = { a: 1 }\nexport const f = () => ++sizes.a',
    ],
    right: [
      'export const f = () => { const seen = new Map<string, number>(); return seen.size }',
      "import { more } from './more.ts'\nexport const names: ReadonlySet<string> = new Set([...more, 'a'])",
      "export const names: ReadonlyMap<string, number> = new Map([['a', 1]])",
      "export const unit = new RegExp(String.raw`\\d+(k|m)`, 'i')",
      'export const sizes = { small: 1, large: 2 } as const',
      'export const a = { codes: [1, 2] as const } as const',
      'export const groups: ReadonlyMap<string, readonly number[]> = new Map([["a", [1, 2]]])',
      'export const sum: (list: readonly number[]) => number = (list) => list.length',
      'export const steps = [{ at: 1, go: () => 2 }, { at: 2, go: () => 3 }] as const',
      'export const insertRows = defineEdit<A>()({ name: "insertRows" })',
      "export const deleteRows = defineEdit<A>()({ name: 'deleteRows', example: { rows: [Schema.decodeUnknownSync(RowId)('r_1')] } })",
      'export const sizes: { readonly small: number } = { small: 1 }',
      'export const Name = Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(200))',
      'export const Tidy = Name.pipe(Schema.optional)',
      'export const Weight = Schema.Finite.check(Schema.isGreaterThan(0)).pipe(Schema.decodeTo(Amount))',
      "import { Schema, Struct } from 'effect'\nexport const Look = Schema.Struct(Struct.map(Schema.Struct({ bold: Schema.Boolean }).fields, Schema.optional))",
      'export const Row = Schema.Struct({ id: Schema.String })',
      'export const limit = 10 * 1024',
      'const digits = /^\\d+$/i\nexport const f = (s: string) => digits.test(s)',
      "import { defineType } from '@office/core'\nexport const sheet = defineType<Reader, Writer>()({ name: 'sheet', edits: [insertRows], open: () => read() })",
      [
        'packages/core/src/actions/search.ts',
        "import { finds, record } from '../define/action.ts'\nexport const search = finds({ title: 'Search', input: record({ query: Schema.String }) })",
      ],
      [
        'packages/core/src/define/record.ts',
        'export const record = (shape: Shape) => exactly(shape)\nexport const Empty = record({})',
      ],
      [
        'packages/sheet/src/formulas/maths/abs.ts',
        "import { defineFunction } from '../../values/define-function.ts'\nexport const abs = defineFunction({ name: 'ABS', takes: ['number'], errors: 'passed', calculate: (_, x) => Math.abs(x) })",
      ],
    ],
  },
  {
    id: 'use-lifetime',
    stops: 'Timers and listeners that keep running',
    visit: (n, { file }) =>
      /\/lifetime\.ts$/.test(file)
        ? undefined
        : names(n, ['setTimeout', 'setInterval', 'setImmediate', 'requestAnimationFrame', 'requestIdleCallback']) ||
            (ts.isCallExpression(n) && /\.(addEventListener|subscribe)$/.test(said(n.expression))) ||
            (ts.isBinaryExpression(n) &&
              n.operatorToken.kind === K.EqualsToken &&
              ts.isPropertyAccessExpression(n.left) &&
              /^on[a-z]+$/.test(n.left.name.text))
          ? 'Nothing stops this when the file closes. Use lifetime.after, lifetime.every or lifetime.listen'
          : ts.isCallExpression(n) &&
              /\blifetime\.after$/.test(said(n.expression)) &&
              /^(0|1)$/.test(n.arguments[0]?.getText() ?? '')
            ? 'Waiting a moment hides the cause. Find what is not ready yet, and wait for that'
            : undefined,
    wrong: [
      'export const f = (go: () => void) => setTimeout(go, 5)',
      'const delay = setTimeout\nexport const f = (go: () => void) => delay(go, 5)',
      "export const f = (e: EventTarget) => e.addEventListener('x', () => {})",
      'export const f = (w: Window, go: () => void) => { w.onkeydown = go }',
      'export const f = (lifetime: { readonly after: (ms: number, go: () => void) => void }, go: () => void) => lifetime.after(0, go)',
    ],
    right: [
      'export const f = (lifetime: { readonly after: (ms: number, go: () => void) => void }, go: () => void) => lifetime.after(5, go)',
    ],
  },
  {
    id: 'no-effects',
    stops: 'React effects. There is no exception, and no folder where they are allowed',
    visit: (n) => {
      const banned =
        /^(use(Layout|Insertion)?Effect|useEffectEvent|useImperativeHandle|Component|PureComponent|createRef|forwardRef)$/
      const instead =
        'No effects. Work after a click belongs in its handler. A value that can be worked out is worked out while rendering. To start again, change the key. To follow something outside React, use a hook from editor/hooks'
      if (
        ts.isImportDeclaration(n) &&
        n.moduleSpecifier.text === 'react' &&
        (n.importClause?.name || (n.importClause?.namedBindings && ts.isNamespaceImport(n.importClause.namedBindings)))
      )
        return 'Import what you use from react by name, so nothing comes in unseen'
      if (takes(n, 'react') === 'default' || (importedFrom(n) !== undefined && /^react\//.test(importedFrom(n))))
        return 'Import what you use from react by name, so nothing comes in unseen'
      if (ts.isExportDeclaration(n) && n.moduleSpecifier?.text === 'react')
        return 'Do not pass React on under our own name. Each file imports what it uses from react, so this check sees it'
      if (
        ts.isCallExpression(n) &&
        n.expression.kind === K.ImportKeyword &&
        isText(n.arguments[0]) &&
        /^react(-dom)?(\/|$)/.test(n.arguments[0].text)
      )
        return 'Import what you use from react by name, at the top, so nothing comes in unseen'
      if (banned.test(takes(n, 'react') ?? '')) return instead
      if (ts.isCallExpression(n) && banned.test(said(n.expression).replace(/^React\./, ''))) return instead
    },
    at: 'packages/sheet/src/editor/grid.tsx',
    wrong: [
      "import { useEffect } from 'react'\nexport const a = useEffect",
      "import { useEffect as later } from 'react'\nexport const a = later",
      "import { useLayoutEffect } from 'react'\nexport const a = useLayoutEffect",
      "import React from 'react'\nexport const a = React",
      "import * as R from 'react'\nexport const a = R",
      "import { Component } from 'react'\nexport class Grid extends Component {}",
      "import { useEffect } from 'react/index.js'\nexport const a = useEffect",
      "export { useEffect as useWatch } from 'react'",
      "export * from 'react'",
      "export const load = async () => { const { useEffect: later } = await import('react'); return later }",
      [
        'packages/draw/src/editor/hooks/use-size.ts',
        "import { useEffect } from 'react'\nexport const useSize = () => { useEffect(() => {}, []) }",
      ],
    ],
    right: [
      "import { useSize } from '@office/draw/editor'\nexport const A = () => { useSize(); return null }",
      "import { useReducer } from 'react'\nexport const a = useReducer",
    ],
  },
  {
    id: 'fresh-view',
    stops: 'A panel that goes on showing and changing what was chosen before',
    visit: (n, context) => {
      if (
        !/^packages\/(doc|sheet|deck)\/src\/editor\//.test(context.file) ||
        !isPage(context) ||
        !ts.isCallExpression(n)
      )
        return
      const name = said(n.expression)
      if (
        /^(use[A-Z]\w*|cancel|itemsOf|presentedOn|morphArrival|pictureEntries|view\.can|view\.host\.canDo)$/.test(
          name,
        ) ||
        (name === 'view.host.view' && ts.isPropertyAccessExpression(n.parent) && n.parent.name.text === 'id')
      )
        return
      const asks =
        (!ts.isIdentifier(bare(n.expression)) && isView(rootOf(n.expression))) ||
        n.arguments.some((x) => isView(bare(x)))
      if (asks && whileDrawing(n))
        return 'The compiled page remembers this answer for as long as the view and its deck, book or document are the same objects, and they always are, also after an edit. Ask inside usePart(view.followers, ...) or useRead(view.host, ...), or ask when the person clicks'
    },
    at: 'packages/deck/src/editor/grid.tsx',
    wrong: [
      'export function A({ view }: Open) { const at = view.addressOf(1); return <p>{at}</p> }',
      'export function A({ view }: Open) { const here = wordsHere(view, false); return <p>{here.words}</p> }',
      'export function A({ view, ids }: Open) { return <p>{ids.map((id) => view.addressOf(id))}</p> }',
      'export function A({ view }: Open) { const name = (id: string) => view.elementOf(id)?.name; return <p>{name("a")}</p> }',
      'export function A({ view }: Open) { return <p>{view.deck.tree("a").name}</p> }',
      'export function A({ view }: Open) { const { deck } = view; return <p>{deck.tree("a").name}</p> }',
      'export function A({ view }: Open) { const { deck } = view; return <p>{navigationFor(deck, "a").name}</p> }',
    ],
    right: [
      "export function A({ view }: Open) { const at = usePart(view.followers, 'state', () => view.addressOf(1)); return <p>{at}</p> }",
      'export function A({ view }: Open) { return <button onClick={() => { view.edit([setText(wordsHere(view, false))]) }}>Go</button> }',
      'export function A({ view }: Open) { const name = useRead(view.host, ({ reader }) => reader.tree("a").name); return <p>{name}</p> }',
      "export function A({ view }: Open) { const off = !view.can('setText'); return <p>{off}</p> }",
      'export function A({ view }: Open) { const save = () => { view.edit([]) }; return <button onClick={save}>Go</button> }',
    ],
  },
  {
    id: 'page-in-hooks',
    stops: 'Components that touch the page themselves',
    visit: (n, context) => {
      if (!isPage(context) || find(context.file)?.page || find(context.file)?.network) return
      if (takes(n, 'react') === 'useSyncExternalStore')
        return 'Follow something outside React only in a hook, where its clean-up and its tests are. Then use that hook'
      if (
        names(n, [
          'document',
          'window',
          'ResizeObserver',
          'IntersectionObserver',
          'MutationObserver',
          'localStorage',
          'sessionStorage',
        ]) ||
        (ts.isPropertyAccessExpression(n) &&
          /^(getBoundingClientRect|getClientRects|getComputedStyle|(offset|client|scroll)(Width|Height|Top|Left)|scrollIntoView)$/.test(
            n.name.text,
          ))
      )
        return 'Touching the page makes a component slow and impure. Use or add a hook in editor/hooks'
    },
    at: 'packages/sheet/src/editor/grid.tsx',
    wrong: [
      "import { useSyncExternalStore } from 'react'\nexport const a = useSyncExternalStore",
      'export const A = () => { document.title = "x"; return null }',
      'export const A = (p: { el: HTMLElement }) => <p>{p.el.getBoundingClientRect().width}</p>',
    ],
    right: [
      [
        'packages/draw/src/editor/hooks/use-size.ts',
        "import { useSyncExternalStore } from 'react'\nexport const useSize = (box: Box) => useSyncExternalStore(box.follow, box.size)",
      ],
      'export const A = () => <p>{useSize().width}</p>',
    ],
  },
  {
    id: 'one-owner-of-state',
    stops: 'A copy of a value, which then goes out of date',
    visit: (n, context) => {
      if (!isPage(context) || !ts.isCallExpression(n) || !/^use(State|Reducer)$/.test(said(n.expression))) return
      let fn = n.parent
      while (fn && !ts.isFunctionLike(fn)) fn = fn.parent
      const own = new Set(),
        bind = (name) => (ts.isIdentifier(name) ? own.add(name.text) : name.elements.forEach((e) => bind(e.name)))
      fn?.parameters.forEach((p) => bind(p.name))
      const first = n.arguments[said(n.expression) === 'useReducer' ? 1 : 0]
      // Something made from a prop is the component's own. The prop itself, or a part of it, is a copy.
      const given = first && (ts.isArrowFunction(first) && !ts.isBlock(first.body) ? first.body : first),
        part = (x) =>
          ts.isParenthesizedExpression(x) || ts.isPropertyAccessExpression(x) || ts.isElementAccessExpression(x)
            ? part(x.expression)
            : ts.isBinaryExpression(x)
              ? part(x.left)
              : ts.isIdentifier(x) && own.has(x.text) && !/^initial[A-Z]/.test(x.text)
      if (given && part(given) && !/(^|\.)initial[A-Z]\w*$/.test(given.getText()))
        return 'This copies a prop, and the copy will not follow it. Use the prop. If it is only a starting value, call it initialSomething'
    },
    at: 'packages/sheet/src/editor/cell.tsx',
    wrong: [
      'export const A = ({ value }: { readonly value: string }) => { const [text] = useState(value); return <p>{text}</p> }',
      'export const A = (props: { readonly value: string }) => { const [text] = useState(() => props.value); return <p>{text}</p> }',
      'export const A = ({ value }: { readonly value?: string }) => { const [text] = useState(value ?? ""); return <p>{text}</p> }',
    ],
    right: [
      'export const A = ({ initialText }: { readonly initialText: string }) => { const [text] = useState(initialText); return <p>{text}</p> }',
      'export const A = ({ value }: { readonly value: string }) => <p>{value.trim()}</p>',
      'export const A = (props: { readonly id: string }) => { const [view] = useState(() => openView(props.id)); return <Grid view={view} /> }',
      'export const A = ({ at }: { readonly at: number }) => { const last = useRef(at); return <Grid last={last} /> }',
    ],
  },
  {
    id: 'no-hand-memo',
    stops: 'Memory that someone must keep right by hand',
    visit: (n, context) =>
      isPage(context) && /^(memo|useMemo|useCallback)$/.test(takes(n, 'react') ?? '')
        ? 'The React Compiler does this, and does not forget anything. If something is slow, measure it, and let fewer components follow the value'
        : undefined,
    at: 'packages/sheet/src/editor/grid.tsx',
    wrong: [
      "import { useMemo } from 'react'\nexport const a = useMemo",
      "import { memo } from 'react'\nexport const a = memo",
    ],
    right: ["import { useDeferredValue } from 'react'\nexport const a = useDeferredValue"],
  },
  {
    id: 'plain-conditions',
    stops: 'A stray 0 on the screen',
    visit: (n) =>
      ts.isBinaryExpression(n) &&
      n.operatorToken.kind === K.AmpersandAmpersandToken &&
      ts.isJsxExpression(n.parent) &&
      !ts.isJsxAttribute(n.parent.parent)
        ? 'With && a zero is shown as 0. Write: condition ? <A /> : null'
        : undefined,
    at: 'packages/react/src/files/folder.tsx',
    wrong: ['export const A = ({ count }: { readonly count: number }) => <p>{count && <b>{count}</b>}</p>'],
    right: [
      'export const A = ({ count }: { readonly count: number }) => <p>{count > 0 ? <b>{count}</b> : null}</p>',
      'export const A = (p: { readonly a: boolean; readonly b: boolean }) => <button disabled={p.a && p.b}>Go</button>',
    ],
  },
  {
    id: 'one-file-choice',
    stops: 'The grey file box of the browser inside an editor',
    visit: (n, context) =>
      isPage(context) &&
      context.file !== 'packages/draw/src/editor/choose-files.tsx' &&
      ts.isJsxAttribute(n) &&
      n.name.getText() === 'type' &&
      n.initializer !== undefined &&
      /^\{?\s*['"`]file['"`]\s*\}?$/.test(n.initializer.getText())
        ? 'The browser draws this box itself, and it breaks a toolbar. Use ChooseFiles, DropFiles, or a menu entry with onFiles, from @office/draw/editor'
        : undefined,
    at: 'packages/sheet/src/editor/drawing-panel.tsx',
    wrong: [
      'export const A = () => <input type="file" />',
      "export const A = () => <label>Picture<input type={'file'} hidden /></label>",
    ],
    right: [
      ['packages/draw/src/editor/choose-files.tsx', 'export const A = () => <input type="file" hidden />'],
      'export const A = () => <input type="text" />',
      'export const A = () => <ChooseFiles says="Add audio" accept="audio/wav" onFiles={add} />',
    ],
  },
  {
    id: 'dressed-control',
    stops: 'Lists and text boxes in the look of the browser',
    visit: (n, context) =>
      /^packages\/(draw|sheet|doc|deck)\/src\/editor\//.test(context.file) &&
      (ts.isJsxSelfClosingElement(n) || ts.isJsxOpeningElement(n)) &&
      /^(select|textarea)$/.test(n.tagName.getText()) &&
      !n.attributes.properties.some((p) => ts.isJsxAttribute(p) && p.name.getText() === 'className')
        ? 'Without a class this has the look of the browser. Give it ao-input, or use Chosen, Choice or WritingBox from @office/draw/editor'
        : undefined,
    at: 'packages/deck/src/editor/presenter.tsx',
    wrong: [
      'export const A = () => <select><option>1</option></select>',
      'export const A = () => <textarea rows={3} />',
    ],
    right: [
      'export const A = () => <textarea className="ao-input" rows={3} />',
      'export const A = () => <select className="ao-choice ao-boxed" />',
      ['packages/pdf/src/editor/story.tsx', 'export const A = () => <textarea rows={3} />'],
    ],
  },
  {
    id: 'hot-code',
    stops: 'Creating objects in code that runs for every cell or frame',
    visit: (n, { file }) => {
      if (!/\.hot\.tsx?$/.test(file)) return
      let up = n.parent
      while (up && !ts.isFunctionLike(up)) up = up.parent
      if (!up) return
      if (
        ts.isObjectLiteralExpression(n) ||
        ts.isArrayLiteralExpression(n) ||
        ts.isNewExpression(n) ||
        ts.isArrowFunction(n) ||
        ts.isFunctionExpression(n) ||
        ts.isTemplateExpression(n) ||
        ts.isSpreadElement(n) ||
        (ts.isCallExpression(n) &&
          /\.(map|filter|flatMap|slice|concat|split|entries|keys|values|from|bind)$/.test(said(n.expression)))
      )
        return 'This file runs for every cell or frame, so it creates nothing. Write into memory that the caller made, or move this out of the .hot.ts file'
    },
    at: 'packages/sheet/src/layout/cells.hot.ts',
    wrong: [
      'export function f(x: number) { return { x } }',
      'export function f(x: number[]) { return x.map((y) => y) }',
      'export function f(a: number) { return `${a}px` }',
    ],
    right: [
      'const none = { x: 0 } as const\nexport function f(into: Float64Array, n: number) { for (let i = 0; i < n; i++) into[i] = (into[i] ?? none.x) * 2 }',
      ['packages/sheet/src/layout/lines.ts', 'export const f = (x: number) => ({ x })'],
    ],
  },
  {
    id: 'no-long-spread',
    stops: 'A long list of a customer that overflows the stack',
    visit: (n, { file }) => {
      if (
        !/^packages\/sheet\/src\//.test(file) ||
        isTest(file) ||
        /\.data\.tsx?$/.test(file) ||
        !ts.isCallExpression(n)
      )
        return
      const called = bare(n.expression),
        name = ts.isPropertyAccessExpression(called)
          ? called.name.text
          : ts.isElementAccessExpression(called) && isText(called.argumentExpression)
            ? called.argumentExpression.text
            : ''
      if (!/^(push|unshift|splice|concat|max|min|fromCharCode|fromCodePoint)$/.test(name)) return
      // A list that is written out has a length that we chose, and so has a piece between i and i + 8192.
      const isPiece = (from, to) =>
        from &&
        to &&
        ts.isBinaryExpression(to) &&
        to.operatorToken.kind === K.PlusToken &&
        to.left.getText() === from.getText() &&
        ts.isNumericLiteral(to.right) &&
        Number(to.right.text.replaceAll('_', '')) <= 10_000
      const isShort = (x) => {
        const at = bare(x)
        return ts.isArrayLiteralExpression(at)
          ? at.elements.every((e) => !ts.isSpreadElement(e) || isShort(e.expression))
          : ts.isConditionalExpression(at)
            ? isShort(at.whenTrue) && isShort(at.whenFalse)
            : ts.isCallExpression(at) &&
              ts.isPropertyAccessExpression(at.expression) &&
              (/^(subarray|slice)$/.test(at.expression.name.text)
                ? isPiece(...at.arguments)
                : at.expression.name.text === 'map' && isShort(at.expression.expression))
      }
      return n.arguments.some((x) => ts.isSpreadElement(x) && !isShort(x.expression))
        ? 'A list of 120,000 overflows the stack when it is spread into a call. Use largest, smallest or addAll from packages/sheet/src/model/extremes.ts'
        : undefined
    },
    at: 'packages/sheet/src/read/x.ts',
    wrong: [
      'export const f = (list: readonly number[]): number => Math.max(...list)',
      'export const f = (list: readonly number[]): number => Math.min(1, ...list.map((n) => n + 1))',
      'export const f = (to: number[], list: readonly number[]): void => { to.push(...list) }',
      'export const f = (to: number[], list: readonly number[]): void => { to.unshift(...[0, ...list]) }',
      "export const f = (to: number[], list: readonly number[]): void => { to['push'](...list) }",
      'export const f = (bytes: Uint8Array): string => String.fromCharCode(...bytes)',
      'export const f = (bytes: Uint8Array, from: number, to: number): string => String.fromCharCode(...bytes.subarray(from, to))',
    ],
    right: [
      'export const f = (): readonly number[] => { const to: number[] = []; to.push(...[1, 2]); return to }',
      'export const f = (more: boolean): readonly number[] => { const to: number[] = []; to.push(...(more ? [1, 2] : [])); return to }',
      'export const f = (list: readonly number[]): readonly number[] => [0, ...list]',
      'export const f = (bytes: Uint8Array, i: number): string => String.fromCharCode(...bytes.subarray(i, i + 8192).map((b) => b))',
      'export const f = (a: number, b: number): number => Math.max(a, b)',
      [
        'packages/sheet/src/read/x.test.ts',
        "it('E01 is largest', () => { expect(Math.max(...[1, 2].map((n) => n))).toBe(2) })",
      ],
    ],
  },
  {
    id: 'living-objects',
    stops: 'A component that goes on showing what a file used to say',
    // A file changes in place, so it stays the same object. React Compiler then keeps what a component worked out from it, for ever. Data that is asked for anew with each change is safe, and so is what runs at the moment of an event.
    visit: (n, { file }) => {
      if (!/\.tsx$/.test(file) || isTest(file) || !isPage({ file })) return
      const part = ts.isPropertyAccessExpression(n)
        ? n.name
        : ts.isBindingElement(n)
          ? (n.propertyName ?? n.name)
          : undefined
      if (part === undefined || !ts.isIdentifier(part)) return
      const from = ts.isPropertyAccessExpression(n)
          ? said(n.expression)
          : ts.isVariableDeclaration(n.parent.parent)
            ? (n.parent.parent.initializer?.getText() ?? '')
            : '',
        ofView =
          /^(view|props\.view)$/.test(from) &&
          /^(book|sheet|ground|measured|names|sheetOf|canEdit|state|look|place|panes|zoom|panel|menu|dialog|notice|hover|suggestions|drawing|renaming|waiting|totals|breaksShown)$/.test(
            part.text,
          )
      if (part.text !== 'reader' && !ofView) return
      for (let up = n.parent; up; up = up.parent) {
        if (!ts.isFunctionLike(up)) continue
        if (up.type?.kind === K.VoidKeyword) return
        let to = up.parent
        while (ts.isParenthesizedExpression(to)) to = to.parent
        if (
          ts.isCallExpression(to) &&
          /^(usePartOfFile|useRead|usePart|useState)$/.test(to.expression.getText()) &&
          to.arguments.includes(up)
        )
          return
        if (
          (ts.isJsxExpression(to) && ts.isJsxAttribute(to.parent) && /^on[A-Z]/.test(to.parent.name.getText())) ||
          (ts.isPropertyAssignment(to) && /^on[A-Z]/.test(to.name.getText()))
        )
          return
      }
      return 'This object changes in place, and a compiled component keeps what it worked out from it. Ask for the plain values that you show: usePartOfFile(host, (view) => view.reader...), or useRead for a list that is made anew. A function for an event says : void'
    },
    at: 'packages/sheet/src/editor/formula-bar.tsx',
    wrong: [
      'export function Bar({ host }: Open): ReactNode { const { reader } = useFile(host); return <p>{reader.title}</p> }',
      'export function Bar({ host }: Open): ReactNode { return <p>{host.view().reader.title}</p> }',
      'export function Bar({ view }: Open): ReactNode { const { sheet } = view; return <p>{sheet.name}</p> }',
      'export function Bar({ view }: Open): ReactNode { return <p>{words(view.book)}</p> }',
      'export function Bar({ view }: Open): ReactNode { return <button disabled={!view.canEdit} /> }',
      'export function Bar({ view }: Open): ReactNode { const says = (): string => view.sheet.name; return <p>{says()}</p> }',
    ],
    right: [
      'export function Bar({ host }: Open): ReactNode { const title = usePartOfFile(host, (view) => view.reader.title); return <p>{title}</p> }',
      'export function Bar({ host }: Open): ReactNode { const names = useRead(host, ({ reader }) => reader.names.map((n) => n.name)); return <p>{names.join()}</p> }',
      'export function Bar({ host }: Open): ReactNode { return <button onClick={() => { tell(host.view().reader) }} /> }',
      'export function Bar({ view }: Open): ReactNode { const add = (): void => { view.edit(view.sheet.name) }; return <Press onPress={add} /> }',
      ['packages/sheet/src/editor/cell-words.ts', 'export const title = (view: View): string => view.reader.title'],
    ],
  },
  {
    id: 'one-door',
    stops: 'Reaching the database, the network or a hosting company from anywhere',
    visit: (n, { file }) => {
      const at = find(file)
      if (!at || at.loose || isTest(file)) return
      if (ts.isElementAccessExpression(n) && isText(n.argumentExpression) && n.argumentExpression.text === 'Bun')
        return 'Use the direct Bun capability at its host boundary'
      if (ts.isIdentifier(n) && n.text === 'Bun') {
        const parent = n.parent
        const capability =
          ts.isPropertyAccessExpression(parent) && parent.expression === n
            ? parent.name.text
            : ts.isQualifiedName(parent) && parent.left === n
              ? parent.right.text
              : undefined
        if (!capability) return 'Use a named Bun capability at its host boundary. Do not alias the runtime'
        if (['SQL', 'ReservedSQL'].includes(capability)) {
          if (!file.startsWith('packages/server/src/store/db/'))
            return 'Only server/store/db can use the Bun SQL client'
        } else if (
          !file.startsWith('packages/server/src/deploy/') ||
          !['serve', 'file', 'build', 'gc', 'resolveSync', 'Server', 'ServerWebSocket'].includes(capability)
        )
          return 'Bun file, worker and server effects belong in server/deploy'
      }
      const what = importedFrom(n),
        doors = [
          [
            /^(pg|postgres|kysely|drizzle-orm)(\/|$)/,
            at.database,
            'Only server/store/db reaches the database. A table or a change across tables lists its queries, and store/db runs them',
          ],
          [
            /^(@supabase\/|@cloudflare\/|cloudflare:|wrangler)/,
            at.host,
            'Only server/access and server/deploy name a hosting company, so we can leave it',
          ],
          [/^stripe(\/|$)/, at.payment, 'Only server/plans talks about payment'],
          [
            /^react(-dom)?(\/|$)/,
            at.runs === 'browser' || isEditor(file) || owner(file) === 'react',
            'Only editor/ and the react package use React',
          ],
          [/^node:/, at.runs === 'server', 'An engine uses no files and no network. Pass in what it needs'],
        ]
      for (const [door, open, message] of doors) if (what !== undefined && door.test(what) && !open) return message
      const library =
        what === undefined || /^(\.|node:|@office\/)/.test(what)
          ? undefined
          : what
              .split('/')
              .slice(0, what.startsWith('@') ? 2 : 1)
              .join('/')
      if (library !== undefined && !libraries.has(library) && what !== at.buildTool)
        return `Nobody registered ${library}. Use what we have, or add it to the list of libraries in places.mjs, which is a decision`
      if (
        at.runs !== 'server' &&
        !at.network &&
        !declaredHere(n) &&
        names(n, ['fetch', 'WebSocket', 'EventSource', 'XMLHttpRequest']) &&
        !ts.isExportSpecifier(n.parent)
      )
        return 'Only react/connection talks to the server. Read from there, and nothing is asked for twice'
      if ((ts.isImportSpecifier(n) || ts.isExportSpecifier(n)) && n.propertyName?.text === 'sql')
        return 'Keep the name sql, so that every check sees where a query stands'
      if (
        ts.isImportDeclaration(n) &&
        n.importClause?.namedBindings &&
        ts.isNamespaceImport(n.importClause.namedBindings) &&
        find(resolve(file, n.moduleSpecifier.text))?.database
      )
        return 'Import what you use from store/db by name, so that every check sees it'
      // Which tables a query uses is asked from the database, once for each query in these lists (see tablesOf in ../database/run.mjs). So a query may stand nowhere else.
      if (
        names(n, ['sql']) &&
        !ts.isImportSpecifier(n.parent) &&
        !(
          at.database &&
          (ts.isVariableDeclaration(n.parent) ||
            ts.isFunctionDeclaration(n.parent) ||
            ts.isExportSpecifier(n.parent)) &&
          n.parent.name === n
        )
      ) {
        let up = n.parent
        if (!(ts.isTaggedTemplateExpression(up) && up.tag === n))
          return 'A query is written out in full: sql`...`. Text that is put together while running can say anything'
        while (up && !(ts.isCallExpression(up) && /^define(Table|Together)$/.test(up.expression.getText()))) {
          if (ts.isFunctionLike(up)) {
            up = undefined
            break
          }
          up = up.parent
        }
        if (!up)
          return 'Give the query a name in the list of defineTable, or of defineTogether if it needs several tables. A check runs every query on that list and sees which tables it uses'
      }
      if (at.table && ts.isSourceFile(n)) {
        const own = camel(/([\w-]+)\.tsx?$/.exec(file)[1]),
          tables = []
        ts.forEachChild(n, function walk(x) {
          if (calls(x, 'defineTable')) tables.push(x.arguments[0]?.getText().replace(/['"]/g, ''))
          ts.forEachChild(x, walk)
        })
        if (tables.length !== 1 || camel(tables[0].replaceAll('_', '-')) !== own)
          return `This file must hold exactly one defineTable, for the table it is named after. It holds: ${tables.join(', ') || 'none'}`
      }
    },
    at: 'packages/server/src/actions/share.ts',
    wrong: [
      ['packages/office-addins/src/host/boot.ts', "import { defineConfig } from 'vite'\nexport const a = defineConfig"],
      "import { Pool } from 'pg'\nexport const a = Pool",
      "import { createClient } from '@supabase/supabase-js'\nexport const a = createClient",
      ['packages/server/src/live/room.ts', "import Stripe from 'stripe'\nexport const a = Stripe"],
      ['packages/sheet/src/editor/grid.tsx', "import { useEffect } from 'preact/hooks'\nexport const a = useEffect"],
      ['packages/sheet/src/model/rows.ts', "import { useState } from 'react'\nexport const a = useState"],
      ['packages/sheet/src/model/rows.ts', "import { readFileSync } from 'node:fs'\nexport const a = readFileSync"],
      ['packages/sheet/src/editor/grid.tsx', "export const A = () => <button onClick={() => fetch('/x')}>Go</button>"],
      [
        'packages/server/src/store/grant.ts',
        "export const grant = defineTable('grant', {})\nexport const folder = defineTable('folder', {})",
      ],
      [
        'packages/server/src/store/grant.ts',
        "import { Pool } from 'pg'\nexport const grant = defineTable('grant', { Pool })",
      ],
      [
        'packages/server/src/store/grant.ts',
        "export const grant = defineTable('grant', {})\nexport const all = () => sql`select * from grant`",
      ],
      [
        'packages/server/src/store/grant.ts',
        "export const grant = defineTable('grant', { of: (table: string) => sql.raw('select * from ' + table) })",
      ],
      [
        'packages/server/src/store/grant.ts',
        "export const grant = defineTable('grant', { of: (x: string) => sql`select * from grant where person = ${x}` })",
      ],
      ['packages/server/src/actions/share.ts', 'export const share = () => sql`select * from grant`'],
    ],
    right: [
      [
        'packages/server/src/store/grant.ts',
        "import { defineTable, given, sql } from './db/table.ts'\nexport const grant = defineTable('grant', { help: 'Choose from several people', one: sql`select person from grant where artifact = ${given('artifact')}` })",
      ],
      [
        'packages/server/src/store/db/table.ts',
        'export const sql = (parts: TemplateStringsArray, ...values: readonly Given[]): Query => query(parts, values)',
      ],
      ['packages/server/src/store/db/pool.ts', 'export const open = (address: string) => new Bun.SQL(address)'],
      [
        'packages/server/src/store/together/delete-folder.ts',
        "import { defineTogether, sql } from '../db/table.ts'\nexport const deleteFolder = defineTogether({ tables: ['artifact', 'folder'], run: sql`update artifact set folder = null from folder` })",
      ],
      [
        'packages/server/src/access/sign-in.ts',
        "import { createClient } from '@supabase/supabase-js'\nexport const a = createClient",
      ],
      "export const label = 'Update prices now'",
      "export const help = 'Delete from bin after 30 days'",
    ],
  },
  {
    id: 'one-thing-one-file',
    stops: 'Edits, actions and functions that are hard to find',
    visit: (n, { file }) => {
      const make = find(file)?.one
      if (!make || isTest(file) || !ts.isSourceFile(n)) return
      const stem = /([\w-]+?)(\.hot|\.data)?\.tsx?$/.exec(file)[1],
        name = camel(stem),
        found = []
      for (const d of n.statements.filter(ts.isVariableStatement).flatMap((s) => [...s.declarationList.declarations])) {
        let call = d.initializer,
          outer = call
        while (call && ts.isCallExpression(call)) {
          if (make.some((m) => calls(call, m))) {
            found.push({ name: d.name.getText(), details: outer.arguments[0] })
            break
          }
          call = call.expression
        }
      }
      const kinds = make.join(' or '),
        [one] = found
      // JavaScript keeps some names for itself, such as "if".
      if (found.length !== 1 || (one.name !== name && one.name !== `${name}_`))
        return `This file must hold exactly one ${kinds}, named ${name}. It holds: ${found.map((f) => f.name).join(', ') || 'none'}`
      const said =
          one.details && ts.isObjectLiteralExpression(one.details)
            ? one.details.properties.find((p) => ts.isPropertyAssignment(p) && p.name.getText() === 'name')?.initializer
            : undefined,
        expected = make.includes('defineFunction')
          ? stem.replaceAll('-', file.includes('/formulas/extensions/') ? '_' : '.').toUpperCase()
          : name
      // An action is known by the name of its file alone. It has a title for people, and no second name that could differ.
      if (/\/actions\//.test(file))
        return said ? 'An action has no name of its own. It is called like its file' : undefined
      return isText(said) && said.text === expected
        ? undefined
        : `Its registered name must be '${expected}', like the file. It is: ${said?.getText() ?? 'missing'}`
    },
    at: 'packages/sheet/src/edits/rows/insert-rows.ts',
    wrong: [
      [
        'packages/sheet/src/formulas/extensions/array-constrain.ts',
        "export const arrayConstrain = defineFunction({ name: 'ARRAY.CONSTRAIN' })",
      ],
      'export const a = defineEdit({})',
      "export const insertRows = defineEdit({ name: 'insertRows' })\nexport const b = defineEdit({ name: 'b' })",
      ['packages/sheet/src/formulas/finance/irr.ts', "export const npv = defineFunction({ name: 'NPV' })"],
      ['packages/sheet/src/formulas/maths/sum.ts', "export const sum = defineFunction({ name: 'MIN' })"],
      'export const insertRows = defineEdit({})',
      ['packages/core/src/actions/search.ts', "export const search = finds({ name: 'find', title: 'Search' })"],
    ],
    right: [
      [
        'packages/sheet/src/formulas/extensions/array-constrain.ts',
        "export const arrayConstrain = defineFunction({ name: 'ARRAY_CONSTRAIN' })",
      ],
      "export const insertRows = defineEdit<A, B>()({ name: 'insertRows' })",
      [
        'packages/sheet/src/edits/rows/restore-rows.ts',
        "export const restoreRows = defineInverse<A, B>()({ name: 'restoreRows' })",
      ],
      ['packages/core/src/actions/search.ts', "export const search = finds({ title: 'Search' })"],
      ['packages/sheet/src/formulas/logic/if.ts', "export const if_ = defineFunction({ name: 'IF' })"],
      [
        'packages/sheet/src/formulas/statistics/stdev-s.ts',
        "export const stdevS = defineFunction({ name: 'STDEV.S' })",
      ],
    ],
  },
  {
    id: 'honest-tests',
    stops: 'Tests that cannot fail',
    visit: (n, { file }) => {
      if (!isTest(file) || !ts.isCallExpression(n)) return
      const name = said(n.expression)
      if (/^(vi|jest)\.(mock|doMock|fn|spyOn)$/.test(name))
        return 'Do not replace our own code in a test. Use the real thing. What cannot run here has a stand-in in checks'
      if (
        /\.toThrow(Error)?$/.test(name) &&
        n.arguments[0] &&
        (isText(n.arguments[0]) || ts.isRegularExpressionLiteral(n.arguments[0]))
      )
        return 'Wording may change. Check the reason code'
      if (
        name === 'expect' &&
        n.arguments[0] &&
        (ts.isLiteralExpression(n.arguments[0]) || [K.TrueKeyword, K.FalseKeyword].includes(n.arguments[0].kind))
      )
        return 'This is always the same, whatever the code does. Check what the code gave back'
      if (name === 'expect' && !(ts.isPropertyAccessExpression(n.parent) && n.parent.expression === n))
        return 'Nothing is compared here. Say what it must be'
      if (name === 'expect') {
        let last = n.parent
        while (ts.isPropertyAccessExpression(last.parent) && last.parent.expression === last) last = last.parent
        if (!(ts.isCallExpression(last.parent) && last.parent.expression === last))
          return 'This names a comparison and does not make it. Add the brackets'
      }
      if (
        ts.isPropertyAccessExpression(n.expression) &&
        ts.isCallExpression(n.expression.expression) &&
        said(n.expression.expression.expression) === 'expect' &&
        n.arguments.length === 1 &&
        n.arguments[0].getText() === n.expression.expression.arguments[0]?.getText()
      )
        return 'This compares something with itself. Say what it must be'
      if (/^(it|test|describe)(\.\w+)*\.(skip|only|todo|fails|skipIf|runIf)$/.test(name))
        return 'Every test runs, every time. Fix it, or ask for its line in the spec to be removed'
      if (/^(it|test)$/.test(name) && !/\b(expect|judge)\w*\(/.test(n.arguments[1]?.getText() ?? ''))
        return 'This test checks nothing. Say what must be true'
      if (
        /^(it|test)$/.test(name) &&
        n.arguments[0] &&
        isText(n.arguments[0]) &&
        (!/^[A-Z]\d\d /.test(n.arguments[0].text) ||
          /\[cap:/i.test(n.arguments[0].text.replaceAll(/\[cap:[A-Z][A-Z0-9_-]+\]/g, '')))
      )
        return 'Start the name with the line it proves in capabilities.md, such as S02, and use [cap:SH-01] for expanded IDs'
    },
    at: 'packages/sheet/src/model/rows.test.ts',
    wrong: [
      "it('refuses N05', () => { expect(open()).toBe(1) })",
      "it('N05 refuses [cap:bad id]', () => { expect(open()).toBe(1) })",
      "vi.mock('../layout/lines.ts')",
      "it('S01 refuses', () => { expect(go).toThrow('No such row') })",
      "it('S01 refuses', () => { expect(go).toThrow(/No such row/) })",
      "const s = 'S01 x'\nit.skip(s, () => {})",
      "it.skipIf(slow)('S01 x', () => {})",
      "it('S01 x', () => { [1].length })",
      "it('works', () => { expect(cell()).toBe(1) })",
      "it('S01 sets a cell', () => { expect(1) })",
      "it('S01 sets a cell', () => { expect(1).toBe(1) })",
      "it('S01 sets a cell', () => { expect(cell()) })",
      "it('S01 sets a cell', () => { expect(save).toBe(save) })",
      "it('S01 sets a cell', () => { expect(cell()).toBe })",
      "it('S01 sets a cell', () => { expect(cell()).not.toBeNull })",
    ],
    right: [
      "it('S01 sets a cell', () => { expect(cell()).toBe(1) })",
      "it('S01 sets a cell', () => { expect(cell()).not.toBe(2) })",
      'for (const c of cases) it(c.covers, () => { judge(c) })',
      "it('S01 reads on', () => { reader.skip(4); expect(reader.at).toBe(4) })",
    ],
  },
  {
    id: 'file-size',
    stops: 'Files too long for an agent to read whole',
    visit: (n, { file }) => {
      if (!ts.isSourceFile(n) || isTest(file)) return
      if (/\.data\.tsx?$/.test(file))
        return inside(n, (x) => ts.isFunctionLike(x) && !ts.isTypeNode(x))
          ? 'A .data.ts file holds only a table. Move the code out'
          : undefined
      return n.getLineStarts().length > 400
        ? `This file has ${n.getLineStarts().length} lines, and the limit is 400. Split it by what each part does`
        : undefined
    },
    wrong: [
      'export const a = 1\n'.padEnd(420, '\n'),
      ['packages/draw/src/layout/shapes.data.ts', 'export const f = () => 1'],
    ],
    right: [
      'export const a = 1',
      ['packages/draw/src/layout/shapes.data.ts', `export const shapes = [\n${'  1,\n'.repeat(900)}] as const`],
    ],
  },
]

export function check(source, context, chosen = rules) {
  const found = []
  for (const rule of chosen) for (const hit of rule.each?.(source, context) ?? []) found.push({ rule: rule.id, ...hit })
  const walk = (n) => {
    for (const rule of chosen) {
      const message = rule.visit?.(n, context)
      if (message) found.push({ rule: rule.id, at: ts.isSourceFile(n) ? 0 : n.getStart(source), message })
    }
    ts.forEachChild(n, walk)
  }
  walk(source)
  return found
}
