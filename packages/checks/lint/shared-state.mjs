import { ts } from './parse.mjs'
import { find, resolve } from './places.mjs'
import { K, isText, isEngine, said, isPage, inside, takes, names, makers } from './nodes.mjs'

/** What stands at the top of a file is shared by every open file and every customer. */
export const sharedState = {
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
      home =
        /^packages\/(core\/src\/define\/|server\/src\/(store\/db\/|promises\/promised\.ts$)|sheet\/src\/values\/define-function\.ts$)/,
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
            (f.expression.getText() === 'SchemaTransformation' && from('SchemaTransformation') !== undefined) ||
            // An Effect only says what will be done. It keeps nothing until somebody runs it.
            (f.expression.getText() === 'Effect' &&
              from('Effect') !== undefined &&
              !/^run|Unsafe$/.test(f.name.text)) ||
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
      x.arguments.every((one) => safe(one) || mapped(one, x.expression) || words(one, x.expression)) &&
      (isMaker(x.expression) ||
        (ts.isPropertyAccessExpression(x.expression) &&
          /^\w+(\.\w+)*$/.test(said(x.expression.expression)) &&
          /^(check|annotate|annotateKey|pipe)$/.test(x.expression.name.text)) ||
        ((ts.isCallExpression(x.expression) ||
          (ts.isPropertyAccessExpression(x.expression) && ts.isCallExpression(x.expression.expression))) &&
          made(ts.isCallExpression(x.expression) ? x.expression : x.expression.expression)))
    // The words of a fixed table, taken at once as the words of a schema.
    const words = (x, taker) =>
      ts.isCallExpression(x) &&
      /^Object\.(keys|values)$/.test(said(x.expression)) &&
      said(taker) === 'Schema.Literals' &&
      isMaker(taker) &&
      x.arguments.every(safe)
    // What reads: a function, made once. What it gives back is judged apart.
    const reader = (x) =>
      ts.isCallExpression(x) &&
      ((said(x.expression) === 'ownData' && from('ownData') !== undefined) ||
        (/^Schema\.(((de|en)code(?!To$)\w+)|is)$/.test(said(x.expression)) && from('Schema') !== undefined)) &&
      x.arguments.every(safe)
    // One ID, read from a fixed text. What a schema makes of a list or an object could still be changed.
    const parsed = (x) =>
      ts.isCallExpression(x) &&
      /^(Schema\.decode(Unknown)?Sync\([A-Z]\w*\)|[A-Z]\w*\.make)$/.test(said(x.expression)) &&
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
      reader(x) ||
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
    "import { Schema } from 'effect'\nexport const Row = Schema.Struct({ a: Schema.String })\nexport const first = Schema.decodeUnknownSync(Row)({ a: 'x' })",
    "export const words = Object.values({ a: 'x' })",
    "import { Schema } from 'effect'\nexport const Kind = Schema.Literals(Object.values(makeCache()))",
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
    "import { ownData } from '@office/core'\nconst rows = ownData(Rows)([])\nexport const f = () => rows",
    "import { ownData } from './rows.ts'\nconst rows = ownData(Rows)\nexport const f = () => rows",
    'const rows = Rows.make([])\nexport const f = () => rows',
    'const first = Row.make(makeCache())\nexport const f = () => first',
    [
      'packages/server/src/live/room.ts',
      "import { Effect } from 'effect'\nexport const seen = Effect.succeed(new Map<string, number>())",
    ],
    [
      'packages/server/src/live/room.ts',
      "import { Effect } from 'effect'\nconst seen = Effect.runSync(Effect.sync(() => new Map<string, number>()))\nexport const f = (id: string) => seen.get(id)",
    ],
    [
      'packages/server/src/live/room.ts',
      "import { Effect } from './rows.ts'\nconst seen = Effect.gen(() => 1)\nexport const f = () => seen",
    ],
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
    "import { Schema } from 'effect'\nconst Row = Schema.Struct({ a: Schema.String })\nexport const read = Schema.decodeUnknownSync(Row)",
    "import { Schema } from 'effect'\nconst inFile = { a: 'x' } as const\nexport const Kind = Schema.Literals(Object.values(inFile))",
    "import { Schema, SchemaTransformation } from 'effect'\nexport const Low = Schema.String.pipe(Schema.decodeTo(Schema.String, SchemaTransformation.toLowerCase()))",
    "import { Schema, Struct } from 'effect'\nexport const Look = Schema.Struct(Struct.map(Schema.Struct({ bold: Schema.Boolean }).fields, Schema.optional))",
    'export const Row = Schema.Struct({ id: Schema.String })',
    "import { ownData } from '@office/core'\nconst readRow = ownData(Row)\nexport const f = (stored: unknown) => readRow(stored)",
    'const zero = Amount.make(0)\nexport const f = () => zero',
    'export const limit = 10 * 1024',
    [
      'packages/server/src/live/room.ts',
      "import { Effect } from 'effect'\nexport const greet = Effect.fn('greet')(function* (name: string) { yield* Effect.void; return name })\nexport const now = Effect.sync(() => Date.now())\nexport const both = Effect.gen(function* () { return yield* now })",
    ],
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
}
