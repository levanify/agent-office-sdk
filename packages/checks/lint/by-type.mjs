import { TypeFlags } from 'typescript/async'
import { inGroups } from './types.mjs'
import { handlesAlways } from './catches.mjs'
import { effectByType } from './effect-use.mjs'
import { ts } from './parse.mjs'
import { engines, find, isEditor, isTest } from './places.mjs'

const K = ts.SyntaxKind
const ownerOf = (file) => /^(?:packages\/)?([\w-]+)\//.exec(file)?.[1]
const isEngine = (file) =>
  find(file)?.runs === 'anywhere' && engines.has(ownerOf(file)) && !isEditor(file) && !isTest(file)
const isProduct = (file) =>
  !isTest(file) &&
  find(file) !== undefined &&
  find(file).loose !== true &&
  !file.startsWith('packages/core/src/define/')
const isBrowser = (file) => /\/src\/(editor|web)\/|^packages\/react\//.test(file)
const gather = (node, test) => {
  const found = [],
    walk = (n) => {
      if (test(n)) found.push(n)
      ts.forEachChild(n, walk)
    }
  walk(node)
  return found
}
const bare = (x) =>
  ts.isParenthesizedExpression(x) || ts.isNonNullExpression(x) || ts.isAsExpression(x) || ts.isSatisfiesExpression(x)
    ? bare(x.expression)
    : x
const isPart = (x) => ts.isPropertyAccessExpression(x) || ts.isElementAccessExpression(x)
const rootOf = (x) => {
  let at = bare(x)
  while (isPart(at)) at = bare(at.expression)
  return at
}
const isAssigning = (kind) => kind >= K.FirstAssignment && kind <= K.LastAssignment
const topNames = (source) =>
  new Set(
    source.statements.flatMap((s) =>
      ts.isVariableStatement(s)
        ? s.declarationList.declarations.flatMap((d) => gather(d.name, ts.isIdentifier).map((n) => n.text))
        : ts.isFunctionDeclaration(s) || ts.isClassDeclaration(s)
          ? [s.name?.text]
          : ts.isImportDeclaration(s)
            ? gather(
                s,
                (n) => ts.isIdentifier(n) && !(ts.isImportSpecifier(n.parent) && n.parent.propertyName === n),
              ).map((n) => n.text)
            : [],
    ),
  )
const bindsHere = (scope, name) => {
  const names = (b) =>
      b !== undefined &&
      gather(
        b,
        (n) => ts.isIdentifier(n) && n.text === name && !(ts.isBindingElement(n.parent) && n.parent.propertyName === n),
      ).length > 0,
    lists = (s) =>
      (ts.isVariableStatement(s)
        ? s.declarationList
        : ts.isVariableDeclarationList(s)
          ? s
          : undefined
      )?.declarations.some((d) => names(d.name)) === true ||
      (ts.isFunctionDeclaration(s) && s.name?.text === name)
  return (
    (ts.isFunctionLike(scope) &&
      (scope.parameters.some((p) => names(p.name)) || (ts.isFunctionExpression(scope) && scope.name?.text === name))) ||
    (ts.isBlock(scope) && scope.statements.some(lists)) ||
    (ts.isCatchClause(scope) && names(scope.variableDeclaration)) ||
    ((ts.isForStatement(scope) || ts.isForOfStatement(scope) || ts.isForInStatement(scope)) &&
      scope.initializer !== undefined &&
      lists(scope.initializer)) ||
    (ts.isCaseBlock(scope) && scope.clauses.some((c) => c.statements.some(lists)))
  )
}
const standsAtTop = (name, tops) => {
  if (!ts.isIdentifier(name) || !tops.has(name.text)) return false
  for (let up = name.parent; !ts.isSourceFile(up); up = up.parent) if (bindsHere(up, name.text)) return false
  return true
}
const intoPattern = (x) => {
  const at = bare(x)
  if (ts.isArrayLiteralExpression(at)) return at.elements.flatMap(intoPattern)
  if (ts.isObjectLiteralExpression(at))
    return at.properties.flatMap((p) =>
      ts.isPropertyAssignment(p)
        ? intoPattern(p.initializer)
        : ts.isSpreadAssignment(p)
          ? intoPattern(p.expression)
          : [],
    )
  return ts.isSpreadElement(at)
    ? intoPattern(at.expression)
    : ts.isBinaryExpression(at) && at.operatorToken.kind === K.EqualsToken
      ? intoPattern(at.left)
      : [at]
}
const changedIn = (source) =>
  gather(source, (n) => true).flatMap((n) =>
    ts.isBinaryExpression(n) && isAssigning(n.operatorToken.kind)
      ? intoPattern(n.left)
      : (ts.isPrefixUnaryExpression(n) || ts.isPostfixUnaryExpression(n)) &&
          (n.operator === K.PlusPlusToken || n.operator === K.MinusMinusToken)
        ? [bare(n.operand)]
        : ts.isDeleteExpression(n)
          ? [bare(n.expression)]
          : (ts.isForOfStatement(n) || ts.isForInStatement(n)) && !ts.isVariableDeclarationList(n.initializer)
            ? intoPattern(n.initializer)
            : ts.isCallExpression(n) &&
                /^(Object\s*\.\s*(assign|definePropert(y|ies)|setPrototypeOf)|Reflect\s*\.\s*(set|defineProperty|deleteProperty|setPrototypeOf))$/.test(
                  n.expression.getText(),
                ) &&
                n.arguments[0] !== undefined
              ? [{ handed: n.arguments[0] }]
              : [],
  )

const shared =
  "This is shared by every open file and every customer. What stands at the top of a file may not change, all the way down. Keep it on the file's own state, or make it readonly inside as well"
const perComputer =
  "This depends on the computer's language or time zone. Keep the number, and write dates with draw/locale"
const banned =
  /^(use(Layout|Insertion)?Effect|useEffectEvent|useImperativeHandle|Component|PureComponent|createRef|forwardRef|memo|useMemo|useCallback)$/
async function onlyNumbers(type) {
  if (!type.isUnionType()) return (type.flags & TypeFlags.NumberLike) !== 0
  for (const part of await type.getTypes()) if (!(await onlyNumbers(part))) return false
  return true
}

const sharedConstants = {
  id: 'no-shared-state',
  stops: 'One open file leaking into another, seen by its type',
  async asks(source, { file }, types) {
    if (!isProduct(file)) return []
    const names = source.statements
      .filter(ts.isVariableStatement)
      .flatMap((v) => [...v.declarationList.declarations])
      .filter((d) => d.initializer !== undefined && !ts.isFunctionLike(d.initializer) && ts.isIdentifier(d.name))
      .map((d) => d.name)
    if (names.length === 0) return []
    const changes = await types.changes(await types.checker.getTypeAtLocation(names))
    return names.filter((_, i) => changes[i]).map((node) => ({ node, message: shared }))
  },
}
const changedAtTop = {
  id: 'no-shared-state',
  stops: 'Keeping a value on something that stands at the top of a file',
  async asks(source, { file }, types) {
    if (!isProduct(file)) return []
    const tops = topNames(source),
      found = [],
      functions = []
    for (const to of changedIn(source)) {
      const at = to.handed === undefined ? to : bare(to.handed)
      if (standsAtTop(rootOf(at), tops)) found.push(at)
      else if (to.handed !== undefined || isPart(at)) functions.push(to.handed === undefined ? at.expression : at)
    }
    const kinds = functions.length === 0 ? [] : await types.checker.getTypeAtLocation(functions),
      calls = await Promise.all(kinds.map((t) => types.checker.getSignaturesOfType(t, 0)))
    return [...found, ...functions.filter((_, i) => calls[i].length > 0)].map((node) => ({
      node,
      message:
        "Nothing that stands at the top of a file may be assigned to, and no function may keep a value on itself. One open file would answer for another. Keep it on the file's own state",
    }))
  },
}
const looseRecords = {
  id: 'sound-types',
  stops: 'A field that says readonly, and holds something that anybody may change',
  async asks(source, { file }, types) {
    if (!isEngine(file) || file.startsWith('packages/core/src/define/')) return []
    const named = gather(
      source,
      (n) => ts.isTypeReferenceNode(n) && ts.isIdentifier(n.typeName) && /^(Date|Record)$/.test(n.typeName.text),
    )
      .filter((n) => {
        let up = n.parent
        while (
          ts.isUnionTypeNode(up) ||
          ts.isIntersectionTypeNode(up) ||
          ts.isParenthesizedTypeNode(up) ||
          ts.isTypeOperatorNode(up) ||
          ts.isTypeReferenceNode(up) ||
          ts.isArrayTypeNode(up) ||
          ts.isTupleTypeNode(up)
        )
          up = up.parent
        return (
          ts.isPropertySignatureDeclaration(up) ||
          ts.isTypeAliasDeclaration(up) ||
          ts.isParameterDeclaration(up) ||
          (ts.isPropertyDeclaration(up) && !ts.isPrivateIdentifier(up.name))
        )
      })
      .map((n) => (ts.isTypeReferenceNode(n.parent) && n.parent.typeName.getText() === 'Readonly' ? n.parent : n))
    if (named.length === 0) return []
    const changes = await types.opens(await types.checker.getTypeAtLocation(named))
    return named
      .filter((_, i) => changes[i])
      .map((node) => ({
        node,
        message:
          'Others can change what is inside. Write Readonly<Record<...>> or ReadonlyMap, and keep a moment as a number or a text',
      }))
  },
}
const datesAsText = {
  id: 'repeatable-engine',
  stops: 'A date that is read or written in the time zone of the computer',
  async asks(source, { file }, types) {
    if (!isEngine(file)) return []
    const made = gather(
      source,
      (n) => ts.isNewExpression(n) && bare(n.expression).getText() === 'Date' && n.arguments?.length === 1,
    ).map((n) => n.arguments[0])
    const asText = gather(
      source,
      (n) =>
        ts.isTemplateSpan(n) ||
        (ts.isCallExpression(n) && n.arguments.length > 0 && n.expression.getText() === 'String') ||
        (ts.isBinaryExpression(n) &&
          (n.operatorToken.kind === K.PlusToken || n.operatorToken.kind === K.PlusEqualsToken)) ||
        (isPart(n) &&
          /^(toString|concat)$/.test(
            ts.isPropertyAccessExpression(n) ? n.name.text : (n.argumentExpression.text ?? ''),
          )),
    ).flatMap((n) =>
      ts.isCallExpression(n) ? [n.arguments[0]] : ts.isBinaryExpression(n) ? [n.left, n.right] : [n.expression],
    )
    if (made.length + asText.length === 0) return []
    const kinds = await types.checker.getTypeAtLocation([...made, ...asText]),
      texts = kinds.slice(made.length),
      names = await Promise.all(texts.map((t) => dates(t, types)))
    const numeric = await Promise.all(kinds.slice(0, made.length).map(onlyNumbers))
    return [
      ...made
        .filter((_, i) => !numeric[i])
        .map((node) => ({ node, message: 'Give Date a number. A text is read in the time zone of the computer' })),
      ...asText.filter((_, i) => names[i]).map((node) => ({ node, message: perComputer })),
    ]
  },
}
async function dates(type, types) {
  if (type.isUnionType()) return (await Promise.all((await type.getTypes()).map((t) => dates(t, types)))).includes(true)
  if ((type.flags & TypeFlags.Object) === 0) return false
  const symbol = await type.getSymbol()
  return symbol?.name === 'Date' && types.isLib(symbol)
}
const reactByAnyName = {
  id: 'no-effects',
  stops: 'A part of React that we do not use, whatever it is called and wherever it comes from',
  async asks(source, { file }, types) {
    if (!isBrowser(file) || isTest(file)) return []
    const taken = gather(
        source,
        (n) => ts.isImportSpecifier(n) || (ts.isPropertyAccessExpression(n) && banned.test(n.name.text)),
      ).map((n) => n.name),
      real = await Promise.all(taken.map((n) => types.real(n)))
    return taken
      .filter(
        (_, i) => banned.test(real[i]?.name ?? '') && /^node_modules\/@types\/react\//.test(types.homeOf(real[i])),
      )
      .map((node) => ({
        node,
        message:
          "This is React's own function under another name or from another place. No effects, and no memory by hand. Work after a click belongs in its handler, and a value that can be worked out is worked out while rendering",
      }))
  },
}
const lostFailures = {
  id: 'no-swallowed-error',
  stops: 'Failures that nobody hears about, on one of the ways through',
  at: 'packages/react/src/workspace/tabs.ts',
  wrong: [
    'export const f = (go: () => void) => { try { go() } catch { } }',
    'export const f = (go: () => void) => { try { go() } catch { const report = 0; return report } }',
    'export const f = (p: Promise<void>) => p.catch(() => {})',
    'const ignore = () => {}\nexport const f = (p: Promise<void>) => p.catch(ignore)',
    'function ignore() {}\nexport const f = (p: Promise<void>) => p.then(() => 1, ignore)',
    "import { ignore } from './ignore.ts'\nexport const f = (p: Promise<void>) => p.catch(ignore)",
    [
      'packages/server/src/actions/edit.ts',
      "import { Effect } from 'effect'\nexport const f = (work: Effect.Effect<void, Error>) => Effect.catch(work, () => Effect.void)",
    ],
    [
      'packages/server/src/actions/edit.ts',
      "import { Effect } from 'effect'\nexport const f = (work: Effect.Effect<void, Error>) => work.pipe(Effect.catch(() => Effect.void))",
    ],
    [
      'packages/server/src/actions/edit.ts',
      "import { Stream } from 'effect'\nexport const f = (work: Stream.Stream<number, Error>) => Stream.catch(work, () => Stream.make(0))",
    ],
    [
      'packages/server/src/actions/edit.ts',
      "import { Effect } from 'effect'\nexport const f = (work: Effect.Effect<void, Error>) => Effect.catchCause(work, () => Effect.void)",
    ],
  ],
  right: [
    'export const f = (p: Promise<void>, doors: { readonly report: (problem: unknown) => void }) => p.catch(doors.report)',
    'export const f = (go: () => void) => { try { go() } catch (error) { throw new Error("Could not go", { cause: error }) } }',
    "export const f = (bytes: Uint8Array) => { try { return unzip(bytes) } catch { return refuse('invalid', 'This is not a zip file') } }",
    'export const f = (p: Promise<void>) => p.catch((error: unknown) => report(error))',
    'export const f = (p: Promise<void>) => p.catch(report)',
    [
      'packages/server/src/actions/edit.ts',
      "import { Effect } from 'effect'\nexport const f = (work: Effect.Effect<void, Error>) => Effect.catch(work, (error) => error instanceof RangeError ? Effect.void : Effect.fail(error))",
    ],
    [
      'packages/server/src/actions/edit.ts',
      "import { Cause, Effect } from 'effect'\nexport const f = (work: Effect.Effect<void, Error>, report: (error: unknown) => void) => Effect.catchCause(work, (cause) => Effect.sync(() => { report(Cause.squash(cause)) }))",
    ],
  ],
  async asks(source, _context, types) {
    const clauses = gather(source, ts.isCatchClause),
      given = gather(source, (n) => ts.isCallExpression(n) && ts.isPropertyAccessExpression(n.expression))
        .map((n) =>
          /^(Effect|Stream)\.(catch|catchCause)$/.test(n.expression.getText())
            ? n.arguments.at(-1)
            : n.expression.name.text === 'catch'
              ? n.arguments[0]
              : n.expression.name.text === 'then'
                ? n.arguments[1]
                : undefined,
        )
        .filter((f) => f !== undefined)
    if (clauses.length + given.length === 0) return []
    const functionOf = (fn) => {
      const at = bare(fn)
      if (ts.isFunctionLike(at)) return at
      const own = ts.isIdentifier(at)
        ? gather(
            source,
            (x) => (ts.isFunctionDeclaration(x) || ts.isVariableDeclaration(x)) && x.name?.getText() === at.text,
          )[0]
        : undefined
      return own === undefined || ts.isFunctionDeclaration(own)
        ? own
        : own.initializer !== undefined && ts.isFunctionLike(own.initializer)
          ? own.initializer
          : undefined
    }
    const named = (name) => (name !== undefined && ts.isIdentifier(name) ? name.text : undefined)
    const ways = [
      ...clauses.map((c) => ({ node: c, body: c.block, error: named(c.variableDeclaration?.name) })),
      ...given.map((f) => {
        const fn = functionOf(f)
        return {
          node: f,
          body: fn?.body,
          error: named(fn?.parameters[0]?.name),
          isReport:
            (ts.isIdentifier(f) && f.text === 'report') ||
            (ts.isPropertyAccessExpression(f) && f.name.text === 'report'),
        }
      }),
    ]
    const calls = [...new Set(ways.flatMap((w) => (w.body === undefined ? [] : gather(w.body, ts.isCallExpression))))],
      [ends, onlyFails, gives] = await Promise.all([
        Promise.all(calls.map((c) => neverEnds(c, types))),
        Promise.all(calls.map((c) => neverSucceeds(c, types))),
        Promise.all(given.map((f) => neverGives(f, types))),
      ])
    const stops = new Set(calls.filter((_, i) => ends[i])),
      fails = new Set(calls.filter((_, i) => onlyFails[i])),
      saysNothing = (body) => body !== undefined && ts.isBlock(body) && body.statements.length === 0
    const isFine = ({ body, error, isReport }, i) =>
      (i >= clauses.length && gives[i - clauses.length]) ||
      (isReport === true
        ? !saysNothing(body)
        : body !== undefined &&
          handlesAlways(
            body,
            { stops: (x) => stops.has(x), fails: (x) => fails.has(x), bodyOf: (name) => functionOf(name)?.body },
            error === undefined ? [] : madeFrom(body, error),
          ))
    return ways
      .filter((w, i) => !isFine(w, i))
      .map(({ node }) => ({
        node,
        message:
          'One way through hides the failure. Each way has to throw it again, call report(error), or give back refuse(...). Only a failure that the code recognises by its own class or word may become another answer',
      }))
  },
}
const madeFrom = (body, error) => {
  const names = [error]
  for (const d of gather(body, ts.isVariableDeclaration))
    if (
      d.initializer !== undefined &&
      ts.isIdentifier(d.name) &&
      gather(d.initializer, (n) => ts.isIdentifier(n) && names.includes(n.text)).length > 0
    )
      names.push(d.name.text)
  return names
}
/** Effect.fail(error), and a function of our own that gives such an Effect or Stream back. */
async function neverSucceeds(call, types) {
  const type = await types.checker.getTypeAtLocation(call),
    symbol = await type.getSymbol()
  if (!/^(Effect|Stream)$/.test(symbol?.name ?? '') || !/(^|\/)effect\//.test(types.homeOf(symbol))) return false
  const [success] = type.isTypeReference() ? await types.checker.getTypeArguments(type) : []
  return success !== undefined && (success.flags & TypeFlags.Never) !== 0
}
async function neverEnds(call, types) {
  const signature = await types.checker.getResolvedSignature(call)
  return (
    signature !== undefined && ((await types.checker.getReturnTypeOfSignature(signature)).flags & TypeFlags.Never) !== 0
  )
}
async function neverGives(node, types) {
  const type = await types.checker.getTypeAtLocation(node),
    signatures = await types.checker.getSignaturesOfType(type, 0)
  return (
    signatures.length > 0 &&
    ((await types.checker.getReturnTypeOfSignature(signatures[0])).flags & TypeFlags.Never) !== 0
  )
}

export const typedRules = [
  sharedConstants,
  changedAtTop,
  looseRecords,
  datesAsText,
  reactByAnyName,
  lostFailures,
  effectByType,
]
export async function checkTypes(files, types, chosen = typedRules, called = (file) => file) {
  const asked = files.flatMap(({ file, source }) => chosen.map((rule) => ({ file, source, rule })))
  const answers = await inGroups(asked, ({ file, source, rule }) => rule.asks(source, { file: called(file) }, types))
  return asked.flatMap(({ file, source, rule }, i) =>
    answers[i].map(({ node, message }) => ({ file, rule: rule.id, at: node.getStart(source), message })),
  )
}
