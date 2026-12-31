import { ts } from './parse.mjs'
const K = ts.SyntaxKind
const both = (a, b) => (a === undefined ? b : b === undefined ? a : a && b)
const passing = new Set([
  K.ParenthesizedExpression,
  K.AwaitExpression,
  K.VoidExpression,
  K.TypeOfExpression,
  K.PrefixUnaryExpression,
  K.NonNullExpression,
  K.AsExpression,
  K.SatisfiesExpression,
  K.SpreadElement,
  K.ObjectLiteralExpression,
  K.ArrayLiteralExpression,
  K.PropertyAssignment,
  K.SpreadAssignment,
  K.TemplateExpression,
  K.TemplateSpan,
  K.NewExpression,
  K.PropertyAccessExpression,
  K.ElementAccessExpression,
  K.YieldExpression,
  K.DeleteExpression,
])
const shortCut = new Set([
  K.AmpersandAmpersandToken,
  K.BarBarToken,
  K.QuestionQuestionToken,
  K.AmpersandAmpersandEqualsToken,
  K.BarBarEqualsToken,
  K.QuestionQuestionEqualsToken,
])

const comparing = new Map([
  [K.EqualsEqualsEqualsToken, true],
  [K.InstanceOfKeyword, true],
  [K.InKeyword, true],
  [K.ExclamationEqualsEqualsToken, false],
])
const anything = /^(Error|Object)$/
const names = (x, errors) => {
  let found = false
  const walk = (n) => {
    found ||= ts.isIdentifier(n) && errors.includes(n.text)
    ts.forEachChild(n, walk)
  }
  walk(x)
  return found
}
const recognises = (x, error) => {
  const at = ts.isParenthesizedExpression(x) ? x.expression : x,
    [yes, no] = [
      { then: true, otherwise: false },
      { then: false, otherwise: true },
    ],
    neither = { then: false, otherwise: false }
  if (at !== x) return recognises(at, error)
  if (!names(x, error)) return neither
  if (ts.isPrefixUnaryExpression(x) && x.operator === K.ExclamationToken) {
    const r = recognises(x.operand, error)
    return { then: r.otherwise, otherwise: r.then }
  }
  if (ts.isBinaryExpression(x)) {
    const kind = x.operatorToken.kind,
      a = recognises(x.left, error),
      b = recognises(x.right, error)
    if (kind === K.AmpersandAmpersandToken) return { then: a.then || b.then, otherwise: a.otherwise && b.otherwise }
    if (kind === K.BarBarToken) return { then: a.then && b.then, otherwise: a.otherwise || b.otherwise }
    if (kind === K.InstanceOfKeyword && anything.test(x.right.getText())) return neither
    if (/^(undefined|null)$/.test(x.right.getText()))
      return kind === K.EqualsEqualsEqualsToken ? no : kind === K.ExclamationEqualsEqualsToken ? yes : neither
    return comparing.has(kind) ? (comparing.get(kind) ? yes : no) : neither
  }
  return ts.isCallExpression(x) ? yes : neither
}

/** Effect.sync(() => ...) and its like do what the function in them says, once somebody runs what was given back. */
const runsWhatItHolds = /^Effect\.(sync|suspend)$/
/** `stops` are the calls that never return. `fails` are those whose Effect can only fail: given back, one is the same as a throw. Left lying it does nothing, and a call that takes it may do anything with it. `bodyOf` finds the function behind a name, when it stands in the same file. */
export function handlesAlways(block, how, error = [], isTaken = false, seen = []) {
  const { stops, fails, bodyOf } = how
  const says = (x, used, taken = isTaken) => {
    if (x === undefined || ts.isFunctionLike(x)) return false
    if (ts.isCallExpression(x)) {
      if (
        stops(x) ||
        x.expression.getText() === 'report' ||
        (used && !taken && fails(x)) ||
        (used && x.expression.getText() === 'refuse')
      )
        return true
      const [held] = x.arguments
      if (
        used &&
        !taken &&
        runsWhatItHolds.test(x.expression.getText()) &&
        held !== undefined &&
        ts.isFunctionLike(held)
      )
        return handlesAlways(held.body, how, error, false, seen)
      const own = ts.isIdentifier(x.expression) && used ? bodyOf(x.expression) : undefined
      if (own !== undefined && !seen.includes(own) && handlesAlways(own, how, [], taken, [...seen, own])) return true
      return (
        says(x.expression, true, true) ||
        (x.questionDotToken === undefined && x.arguments.some((a) => says(a, true, true)))
      )
    }
    if (ts.isBinaryExpression(x))
      return (
        says(x.left, used, taken) ||
        (!shortCut.has(x.operatorToken.kind) && says(x.right, used || x.operatorToken.kind === K.EqualsToken, taken))
      )
    if (ts.isConditionalExpression(x))
      return (
        says(x.condition, false) ||
        (((used && recognises(x.condition, error).then) || says(x.whenTrue, used, taken)) &&
          ((used && recognises(x.condition, error).otherwise) || says(x.whenFalse, used, taken)))
      )
    if (!passing.has(x.kind)) return false
    let found = false
    ts.forEachChild(x, (part) => {
      found ||= says(part, used || !ts.isVoidExpression(x), taken)
    })
    return found
  }
  const list = (statements, done) => {
    let falls = done,
      breaks,
      bad = false
    for (const s of statements) {
      const r = one(s, falls)
      bad ||= r.bad
      breaks = both(breaks, r.breaks)
      falls = r.falls
      if (falls === undefined) break
    }
    return { falls, breaks, bad }
  }
  const one = (s, done) => {
    const on = (x, used = false) => ({ falls: done || says(x, used), breaks: undefined, bad: false })
    if (ts.isThrowStatement(s)) return { falls: undefined, breaks: undefined, bad: false }
    if (ts.isReturnStatement(s)) return { falls: undefined, breaks: undefined, bad: !done && !says(s.expression, true) }
    if (ts.isBreakStatement(s) || ts.isContinueStatement(s)) return { falls: undefined, breaks: done, bad: false }
    if (ts.isExpressionStatement(s))
      return stops(s.expression) ? { falls: undefined, breaks: undefined, bad: false } : on(s.expression)
    if (ts.isVariableStatement(s))
      return {
        falls: done || s.declarationList.declarations.some((d) => says(d.initializer, true)),
        breaks: undefined,
        bad: false,
      }
    if (ts.isBlock(s)) return list(s.statements, done)
    if (ts.isLabeledStatement(s)) {
      const r = one(s.statement, done)
      return { falls: both(r.falls, r.breaks), breaks: undefined, bad: r.bad }
    }
    if (ts.isIfStatement(s)) {
      const at = on(s.expression).falls,
        known = recognises(s.expression, error),
        a = one(s.thenStatement, at || known.then),
        b =
          s.elseStatement === undefined
            ? { falls: at || known.otherwise, bad: false }
            : one(s.elseStatement, at || known.otherwise)
      return { falls: both(a.falls, b.falls), breaks: both(a.breaks, b.breaks), bad: a.bad || b.bad }
    }
    if (ts.isSwitchStatement(s)) {
      const at = on(s.expression).falls
      let falls,
        breaks,
        bad = false,
        every = false
      for (const clause of s.caseBlock.clauses) {
        const r = list(clause.statements, both(at, falls))
        falls = r.falls
        breaks = both(breaks, r.breaks)
        bad ||= r.bad
        every ||= ts.isDefaultClause(clause)
      }
      return { falls: both(both(falls, breaks), every ? undefined : at), breaks: undefined, bad }
    }
    if (ts.isTryStatement(s)) {
      const a = list(s.tryBlock.statements, done),
        b = s.catchClause === undefined ? { bad: false } : list(s.catchClause.block.statements, done),
        f = s.finallyBlock === undefined ? undefined : list(s.finallyBlock.statements, done),
        falls = both(a.falls, b.falls)
      return f?.falls === true
        ? { falls: falls === undefined ? undefined : true, breaks: a.breaks, bad: f.bad }
        : { falls, breaks: both(a.breaks, b.breaks), bad: a.bad || b.bad || f?.bad === true }
    }
    if (ts.isDoStatement(s)) {
      const r = one(s.statement, done)
      return { falls: both(r.falls, r.breaks), breaks: undefined, bad: r.bad }
    }
    if (ts.isForStatement(s) || ts.isForOfStatement(s) || ts.isForInStatement(s) || ts.isWhileStatement(s)) {
      const at = ts.isForStatement(s) ? done : on(s.expression).falls,
        r = one(s.statement, at)
      return { falls: both(at, r.breaks), breaks: undefined, bad: r.bad }
    }
    return { falls: done, breaks: undefined, bad: false }
  }
  if (!ts.isBlock(block)) return says(block, true)
  const end = list(block.statements, false)
  return !end.bad && end.falls !== false && end.breaks !== false
}
