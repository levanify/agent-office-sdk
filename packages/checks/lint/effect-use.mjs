import { ts } from './parse.mjs'
import { isTest } from './places.mjs'
import { K, enclosing, importedFrom, inside, isEngine, isOfEffect, partOfEffect } from './nodes.mjs'

/** The parts of Effect that only describe or work out a value. Nothing of them runs, waits or keeps anything. */
const pure = [
  'Option',
  'Result',
  'Schema',
  'SchemaAST',
  'SchemaGetter',
  'SchemaIssue',
  'SchemaTransformation',
  'Struct',
]
/** The add-ins work nothing out. They ask Excel and PowerPoint, wait for the answer and undo what they began. */
const asksOffice = /^packages\/office-addins\/src\//
/** Programs start a process with @office/core for every call, and the index of Effect loads everything. */
const startsOften = ({ file }) => /^packages\/core\/src\//.test(file) && !isTest(file)
const homeOfDefaults = /^packages\/core\/src\/define\//
/** Where a program meets somebody who speaks promises, sockets or timers. Everywhere else an Effect is given back. */
const starts =
  /^packages\/server\/src\/(promises\/|live\/|http\/http-door\.ts$|deploy\/work-for\.ts$|store\/together\/going\.ts$)/

/** The function body of Effect.gen and Effect.fn, whatever stands between: Effect.gen({ self: this }, function* () {}). */
export const isEffectBody = (f) => {
  if (f === undefined || !ts.isFunctionExpression(f) || f.asteriskToken === undefined) return false
  const taker = f.parent
  if (!ts.isCallExpression(taker) || !taker.arguments.includes(f)) return false
  const made = ts.isCallExpression(taker.expression) ? taker.expression.expression : taker.expression
  return /^Effect\.(gen|fn|fnUntraced)$/.test(made.getText())
}

/** Effect as we use it: which parts, where it starts, and how a failure is caught. */
export const effectRules = [
  {
    id: 'effect-parts',
    stops: 'An engine that does something, and parts of Effect that may change in any release',
    visit: (n, context) => {
      const from = importedFrom(n)
      if (from === undefined) return
      if (/^zod(\/|$)/.test(from)) return 'Zod has gone from here. Write the shape with Schema from effect'
      const allowed = (name) => pure.includes(name) || (name === 'Effect' && homeOfDefaults.test(context.file)),
        said = `An engine only works values out, so it takes these parts of effect: ${pure.join(', ')}. What waits, reads or runs belongs in the server`
      if (/^effect\//.test(from)) {
        if (!startsOften(context) || ts.isImportTypeNode(n))
          return 'Import from effect itself. What stands behind another door of it, such as effect/unstable, may change in any release'
        const part = partOfEffect(n)
        if (part !== undefined && n.importClause.phaseModifier === K.TypeKeyword) return
        return part === undefined
          ? "In core write import * as Schema from 'effect/Schema', one line for each part, and take nothing from effect/unstable"
          : allowed(part)
            ? undefined
            : said
      }
      if (from !== 'effect' || !isEngine(context) || asksOffice.test(context.file)) return
      if (!ts.isImportDeclaration(n)) return ts.isImportTypeNode(n) ? undefined : said
      const { importClause: clause } = n
      if (clause?.isTypeOnly || clause?.phaseModifier === K.TypeKeyword) return
      const list = clause?.namedBindings
      if (list === undefined || !ts.isNamedImports(list) || clause.name !== undefined) return said
      const taken = list.elements.filter((e) => !e.isTypeOnly)
      if (taken.some((e) => !allowed((e.propertyName ?? e.name).text))) return said
      return taken.length > 0 && startsOften(context)
        ? "Programs start a process with core for every call, and this loads all of Effect. Write import * as Schema from 'effect/Schema', one line for each part"
        : undefined
    },
    at: 'packages/sheet/src/model/rows.ts',
    wrong: [
      "import { Effect } from 'effect'\nexport const a = Effect.succeed(1)",
      "import { Effect as Schema } from 'effect'\nexport const a = Schema.succeed(1)",
      "import { Schema, Ref } from 'effect'\nexport const a = [Schema.String, Ref.make(0)] as const",
      "import * as All from 'effect'\nexport const a = All.Schema.String",
      "export { Effect } from 'effect'",
      "export const a = () => import('effect')",
      "import { z } from 'zod'\nexport const a = z.string()",
      "import * as Schema from 'effect/Schema'\nexport const a = Schema.String",
      ['packages/core/src/define/row.ts', "import { Schema } from 'effect'\nexport const a = Schema.String"],
      [
        'packages/core/src/changes/row.ts',
        "import { type Brand, Result } from 'effect'\nexport type A = Brand.Brand<'A'>\nexport const a = Result.succeed(1)",
      ],
      ['packages/core/src/changes/row.ts', "import { String } from 'effect/Schema'\nexport const a = String"],
      [
        'packages/core/src/changes/row.ts',
        "import * as Effect from 'effect/Effect'\nexport const a = Effect.succeed(1)",
      ],
      ['packages/core/src/changes/row.ts', "import * as sql from 'effect/unstable/sql'\nexport const a = sql"],
      ['packages/server/src/http/edit.ts', "import { z } from 'zod/v4'\nexport const a = z.string()"],
      ['packages/server/src/http/edit.test.ts', "import type { ZodType } from 'zod'\nexport type A = ZodType"],
      [
        'packages/server/src/http/edit.ts',
        "import { HttpClient } from 'effect/unstable/http'\nexport const a = HttpClient.get",
      ],
      ['packages/server/src/http/edit.ts', "export type A = import('effect/unstable/sql').SqlClient"],
      ['packages/office-addins/src/excel/range.ts', "import { sql } from 'effect/unstable/sql'\nexport const a = sql"],
    ],
    right: [
      "import { Option, Result, Schema, SchemaTransformation, Struct } from 'effect'\nexport const a = () => [Option, Result, Schema, SchemaTransformation, Struct]",
      "import { type Brand, Schema } from 'effect'\nexport type A = Brand.Brand<'A'>\nexport const Name = Schema.String",
      "import type { SchemaIssue } from 'effect'\nexport type A = SchemaIssue.Issue",
      [
        'packages/core/src/define/usual.ts',
        "import * as Effect from 'effect/Effect'\nimport * as Schema from 'effect/Schema'\nexport const No = Schema.Boolean.pipe(Schema.withDecodingDefault(Effect.succeed(false)))",
      ],
      [
        'packages/core/src/changes/row.ts',
        "import type { Brand } from 'effect'\nexport type A = Brand.Brand<'A'>\nexport type B = import('effect').SchemaIssue.Issue",
      ],
      ['packages/core/src/changes/row.test.ts', "import { Schema } from 'effect'\nexport const a = Schema.String"],
      [
        'packages/server/src/http/edit.ts',
        "import { Effect } from 'effect'\nexport const one = () => Effect.succeed(1)",
      ],
      [
        'packages/office-addins/src/excel/range.ts',
        "import { Effect } from 'effect'\nexport const one = () => Effect.succeed(1)",
      ],
    ],
  },
  {
    id: 'effect-checks',
    stops: 'A value that got its type without its checks, such as an ID that is no ID',
    visit: (n, { file }) =>
      !isTest(file) &&
      (((ts.isPropertyAssignment(n) || ts.isShorthandPropertyAssignment(n)) &&
        /^['"]?disableChecks['"]?$/.test(n.name.getText())) ||
        (ts.isStringLiteral(n) && n.text === 'disableChecks' && ts.isComputedPropertyName(n.parent)) ||
        (ts.isPropertyAccessExpression(n) && n.name.text === 'disableChecks'))
        ? 'Leave disableChecks out. What we made ourselves goes through make with its checks, what we stored through ownData, and what comes from outside through a Result'
        : undefined,
    at: 'packages/core/src/changes/rows.ts',
    wrong: [
      "import * as Schema from 'effect/Schema'\nconst Id = Schema.NonEmptyString\nexport const f = (s: string) => Id.make(s, { disableChecks: true })",
      "import * as Schema from 'effect/Schema'\nconst Id = Schema.NonEmptyString\nexport const f = (s: string, disableChecks: boolean) => Id.make(s, { disableChecks })",
      "import * as Schema from 'effect/Schema'\nconst Id = Schema.NonEmptyString\nexport const f = (s: string) => Id.make(s, { ['disableChecks']: true })",
      [
        'packages/server/src/store/rows.ts',
        "import { Schema } from 'effect'\nexport class Row extends Schema.Class<Row>('Row')({ id: Schema.NonEmptyString }) {}\nexport const f = (id: string) => new Row({ id }, { 'disableChecks': true })",
      ],
    ],
    right: [
      "import * as Schema from 'effect/Schema'\nconst Id = Schema.NonEmptyString\nexport const f = (s: string) => Id.make(s)",
      [
        'packages/core/src/changes/rows.test.ts',
        "import { Schema } from 'effect'\nconst Id = Schema.NonEmptyString\nexport const wrong = Id.make('', { disableChecks: true })",
      ],
    ],
  },
  {
    id: 'effect-start',
    stops: 'An Effect that starts in the middle of the server, where nobody can stop it or hear that it failed',
    visit: (n, { file }) =>
      /^packages\/server\/src\//.test(file) &&
      !isTest(file) &&
      !starts.test(file) &&
      (ts.isPropertyAccessExpression(n)
        ? n.expression.getText() === 'Effect' && /^run(Promise|Fork|Callback)/.test(n.name.text)
        : ts.isBindingElement(n) &&
          /^run(Promise|Fork|Callback)/.test((n.propertyName ?? n.name)?.getText() ?? '') &&
          n.parent.parent.initializer?.getText() === 'Effect') &&
      isOfEffect(n, 'Effect')
        ? 'Give the Effect back, and let the caller run it with yield*. Only promises/ turns an Effect into a promise, and only the places that hear a socket or a timer start one'
        : undefined,
    at: 'packages/server/src/actions/edit.ts',
    wrong: [
      "import { Effect } from 'effect'\nexport const f = (work: Effect.Effect<number>) => Effect.runPromise(work)",
      "import { Effect } from 'effect'\nexport const f = (work: Effect.Effect<number>) => { Effect.runFork(work) }",
      "import { Effect } from 'effect'\nexport const f = Effect.runPromiseExit",
      "import { Effect } from 'effect'\nexport const f = (work: Effect.Effect<number>) => { const { runPromise } = Effect; return runPromise(work) }",
    ],
    right: [
      "import { Effect } from 'effect'\nexport const f = (work: Effect.Effect<number>) => Effect.map(work, (n) => n + 1)",
      [
        'packages/server/src/promises/promised.ts',
        "import { Effect } from 'effect'\nexport const f = (work: Effect.Effect<number>) => Effect.runPromise(work)",
      ],
      [
        'packages/server/src/actions/edit.test.ts',
        "import { Effect } from 'effect'\nexport const f = (work: Effect.Effect<number>) => Effect.runPromise(work)",
      ],
    ],
  },
  {
    id: 'effect-catch',
    stops: 'A try block that looks as if it catches the failure of an Effect, and never does',
    visit: (n) => {
      if (!ts.isTryStatement(n)) return
      const body = enclosing(n)
      return isEffectBody(body) &&
        inside(n.tryBlock, (x) => ts.isYieldExpression(x) && x.asteriskToken !== undefined && enclosing(x) === body)
        ? 'This try never sees a failure: a yield* that fails leaves the function at once, past catch and past finally. Use Effect.catch, Effect.catchTag or unlessShut, and Effect.ensuring in place of finally'
        : undefined
    },
    at: 'packages/server/src/actions/edit.ts',
    wrong: [
      "import { Effect } from 'effect'\nexport const f = (work: Effect.Effect<number, Error>) => Effect.gen(function* () { try { return yield* work } catch { return 0 } })",
      "import { Effect } from 'effect'\nexport const f = Effect.fn('f')(function* (work: Effect.Effect<number, Error>, done: () => void) { try { return yield* work } finally { done() } })",
      "import { Effect } from 'effect'\nexport class A { f(work: Effect.Effect<number, Error>) { return Effect.gen({ self: this }, function* () { try { if (this instanceof A) { yield* work } return 1 } catch { return 0 } }) } }",
    ],
    right: [
      "import { Effect } from 'effect'\nexport const f = (work: Effect.Effect<number, Error>, report: (problem: unknown) => void) => Effect.gen(function* () { return yield* Effect.catch(work, (error) => { report(error); return Effect.succeed(0) }) })",
      "import { Effect } from 'effect'\nexport const f = (text: string, report: (problem: unknown) => void) => Effect.gen(function* () { try { new URL(text) } catch (error) { report(error) } yield* Effect.void })",
      'export function* f(list: Iterable<number>, done: () => void) { try { yield* list } finally { done() } }',
    ],
  },
]

/** An error with a tag was made to be caught by that tag, and throw takes this away from it. */
const isTold = async (type, types) => {
  if (type.isUnionType()) {
    const each = await Promise.all((await type.getTypes()).map((t) => isTold(t, types)))
    return each.includes(true)
  }
  const names = (await types.checker.getPropertiesOfType(type)).map((p) => p.name)
  return ['_tag', 'message', 'name'].every((name) => names.includes(name))
}
export const effectByType = {
  id: 'effect-throw',
  stops: 'A failure that callers may expect, thrown inside an Effect so that nobody can catch it',
  at: 'packages/server/src/actions/edit.ts',
  wrong: [
    "import { Effect, Schema } from 'effect'\nclass Gone extends Schema.TaggedError<Gone>()('Gone', {}) {}\nexport const f = Effect.fn('f')(function* () { yield* Effect.void; throw new Gone() })",
    "import { Effect } from 'effect'\nimport type { Gone } from './gone.ts'\nexport const f = (gone: Gone | undefined) => Effect.gen(function* () { yield* Effect.void; if (gone !== undefined) { throw gone } })",
  ].map((code) => [
    'packages/server/src/actions/edit.ts',
    code,
    {
      'packages/server/src/actions/gone.ts':
        "import { Schema } from 'effect'\nexport class Gone extends Schema.TaggedError<Gone>()('Gone', {}) {}",
    },
  ]),
  right: [
    "import { Effect, Schema } from 'effect'\nclass Gone extends Schema.TaggedError<Gone>()('Gone', {}) {}\nexport const f = Effect.fn('f')(function* () { yield* Effect.void; return yield* new Gone() })",
    "import { Effect } from 'effect'\nexport const f = Effect.fn('f')(function* () { yield* Effect.void; throw new Error('Nobody has joined this type') })",
    "import { Schema } from 'effect'\nclass Gone extends Schema.TaggedError<Gone>()('Gone', {}) {}\nexport const f = () => { throw new Gone() }",
  ],
  async asks(source, _context, types) {
    const thrown = [],
      walk = (n) => {
        if (ts.isThrowStatement(n) && isEffectBody(enclosing(n))) thrown.push(n.expression)
        ts.forEachChild(n, walk)
      }
    walk(source)
    if (thrown.length === 0) return []
    const kinds = await types.checker.getTypeAtLocation(thrown),
      told = await Promise.all(kinds.map((type) => isTold(type, types)))
    return thrown
      .filter((_, i) => told[i])
      .map((node) => ({
        node,
        message:
          'Thrown here, this becomes a fault of the program, and Effect.catch and Effect.catchTag never see it. Write return yield* and the error',
      }))
  },
}
