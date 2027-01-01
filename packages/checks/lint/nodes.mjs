// What the rules ask about a piece of code.
import { ts } from './parse.mjs'
import { engines, find, isEditor, isTest, layers } from './places.mjs'
export const K = ts.SyntaxKind
export const isText = (n) => n !== undefined && (ts.isStringLiteral(n) || ts.isNoSubstitutionTemplateLiteral(n))
/** Other people's code has no place in our map, so it is judged as if it were an engine. */
export const isEngine = ({ file, engine }) =>
  engine ?? (find(file)?.runs === 'anywhere' && engines.has(owner(file)) && !isEditor(file) && !isTest(file))
/** Every way to bring in other code: import, export from, import(), and import types. */
export const importedFrom = (n) =>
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
export const rank = (p) => layers.findIndex((l) => l.includes(p))
export const owner = (file) => file.match(/^(?:packages\/)?([\w-]+)\//)?.[1]
export const bare = (x) => (ts.isParenthesizedExpression(x) || ts.isNonNullExpression(x) ? bare(x.expression) : x)
export const said = (x) => {
  const at = bare(x)
  return ts.isPropertyAccessExpression(at)
    ? `${said(at.expression)}.${at.name.text}`
    : ts.isElementAccessExpression(at) && isText(at.argumentExpression)
      ? `${said(at.expression)}.${at.argumentExpression.text}`
      : at.getText()
}
/** import * as Schema from 'effect/Schema' takes the part Schema, and does not load the others. */
export const partOfEffect = (n) => {
  const whole = ts.isImportDeclaration(n) ? n.importClause?.namedBindings : undefined
  return whole !== undefined && ts.isNamespaceImport(whole)
    ? /^effect\/([A-Z]\w*)$/.exec(importedFrom(n) ?? '')?.[1]
    : undefined
}
export const isOfEffect = (n, name) =>
  n
    .getSourceFile()
    .statements.some(
      (s) =>
        ts.isImportDeclaration(s) &&
        (importedFrom(s) === 'effect'
          ? s.importClause?.namedBindings?.elements?.some((e) => e.name.text === name && !e.propertyName)
          : partOfEffect(s) === name && s.importClause.namedBindings.name.text === name),
    )
/** class Own extends Schema.TaggedError<Own>()('Own', {...}) {} has nothing of its own, so it promises exactly what its parent does. */
export function isToldError(n, up) {
  if (!up || !ts.isCallExpression(up) || !ts.isCallExpression(up.expression) || n.members.length > 0) return false
  const { expression: made, arguments: given } = up,
    own = n.name?.text
  return (
    made.expression.getText() === 'Schema.TaggedError' &&
    made.arguments.length === 0 &&
    made.typeArguments?.[0]?.getText() === own &&
    /^(\{ readonly brand: unique symbol \})?$/.test(made.typeArguments[1]?.getText() ?? '') &&
    made.typeArguments.length < 3 &&
    given.length === 2 &&
    isText(given[0]) &&
    given[0].text === own &&
    ts.isObjectLiteralExpression(given[1]) &&
    isOfEffect(n, 'Schema')
  )
}
/** class Own extends Context.Service<Own, {...}>()('office/Own') {} is a key that only carries a type. */
export const isKey = (n, up) =>
  up !== undefined &&
  n.members.length === 0 &&
  ts.isCallExpression(up) &&
  ts.isCallExpression(up.expression) &&
  up.expression.expression.getText() === 'Context.Service' &&
  up.expression.typeArguments?.[0]?.getText() === n.name?.text &&
  up.arguments.length === 1 &&
  isText(up.arguments[0]) &&
  isOfEffect(n, 'Context')
export const calls = (n, name) => ts.isCallExpression(n) && said(n.expression) === name
/** Components, hooks, and everything else that runs in the page. */
export const isPage = ({ file, engine }) =>
  engine ??
  (!isTest(file) && (find(file)?.runs === 'browser' || isEditor(file) || /^(app|packages\/react)\/src\//.test(file)))
export const inside = (n, test) => {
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
export const specifierOf = (n) =>
  ts.isImportSpecifier(n)
    ? n.parent.parent.parent.moduleSpecifier
    : ts.isExportSpecifier(n)
      ? n.parent.parent.moduleSpecifier
      : undefined
export const takes = (n, from) => (specifierOf(n)?.text === from ? (n.propertyName ?? n.name).text : undefined)
const declaredIn = new WeakMap()
const declaredBy = (s) =>
  ts.isVariableStatement(s)
    ? s.declarationList.declarations.map((d) => d.name.getText())
    : ts.isImportDeclaration(s) &&
        s.importClause?.namedBindings !== undefined &&
        ts.isNamedImports(s.importClause.namedBindings)
      ? s.importClause.namedBindings.elements.map((e) => e.name.text)
      : []
/** A name that this file imports or makes itself is not the one that the page offers. */
export const declaredHere = (n) => {
  if (!ts.isIdentifier(n)) return false
  let top = n
  while (!ts.isSourceFile(top)) top = top.parent
  let here = declaredIn.get(top)
  if (here === undefined) declaredIn.set(top, (here = new Set(top.statements.flatMap(declaredBy))))
  return here.has(n.text)
}
export const names = (n, list) =>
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
/** The functions that may make something at the top of a file, because what they make never changes. They are written in core/src/define, in server/src/store/db, in server/src/promises/promised.ts and in sheet/src/values/define-function.ts, and nowhere else. */
export const makers =
  /^(define(Edit|EditLike|Inverse|Function|FolderEdit|States|Table|Type)|reads|readsParts|part|writes|finds|makes|undoes|personOnly|needsPerson|record|nonEmpty|someOf|lastingId|counting|listOf|told|oneBy|named|byDefault|turnedInto|madeFirst|address|isAddress|lastingText|lastingNumber|trusted|taking|giving|word|forms|lazy|createContext|sql|given|defineTogether|promised)$/
export const camel = (s) => s.replace(/-(\w)/g, (_, c) => c.toUpperCase())

/** Whether something runs each time a component draws, also inside a list function or in a small function that the drawing calls. */
export const nameOfFunction = (f) =>
  (ts.isFunctionDeclaration(f) ? f.name : ts.isVariableDeclaration(f.parent) ? f.parent.name : undefined)?.getText()
export const enclosing = (n) => {
  let up = n.parent
  while (up && !ts.isFunctionLike(up)) up = up.parent
  return up
}
export function whileDrawing(n, known = new Set()) {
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
export const rootOf = (x) => {
  let at = bare(x)
  while (ts.isPropertyAccessExpression(at) || ts.isElementAccessExpression(at) || ts.isCallExpression(at))
    at = bare(at.expression)
  return at
}
export const isView = (x) => ts.isIdentifier(x) && /^(view|writer|deck|book|doc)$/.test(x.text)

/** Something with a licence, such as a typeface, must keep its notice. */
export const licence = /^\/\*![\s\S]*SPDX-License-Identifier: [\w.-]+[\s\S]*\*\/$/
const readsUnknown = (x) => /^(readAs|(ownData|Schema\.(decodeUnknown\w+|is))\(.*\))$/s.test(said(x))
/** const read = Schema.decodeUnknownSync(Row), at the top of the same file. So a loop makes its reader once. */
const isReaderHere = (x) =>
  ts.isIdentifier(x) &&
  x
    .getSourceFile()
    .statements.some(
      (s) =>
        ts.isVariableStatement(s) &&
        (s.declarationList.flags & ts.NodeFlags.Const) !== 0 &&
        s.declarationList.declarations.some(
          (d) => d.name.getText() === x.text && d.initializer !== undefined && readsUnknown(d.initializer),
        ),
    )

export const isReader = (x) => readsUnknown(x) || isReaderHere(x)
/** Everything that these rules say about one file. */
export function foundBy(chosen, source, context) {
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
