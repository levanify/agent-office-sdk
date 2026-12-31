const model = 'packages/sheet/src/model/x.ts',
  grid = 'packages/sheet/src/editor/grid.tsx',
  http = 'packages/server/src/http/edit.ts',
  grant = 'packages/server/src/store/grant.ts',
  table = 'packages/server/src/store/db/table.ts'
const at = (file, ...codes) => codes.map((code) => [file, code])
const change = { 'packages/server/src/store/change.ts': 'export const changes = 1' },
  sqlOf = {
    [table]:
      'export const sql = (parts: TemplateStringsArray): string => parts.join()\nexport const defineTable = (name: string, parts: object) => Object.freeze({ name, parts })',
  }
const caught = (body, ...before) => [
  model,
  [...before, `export const f = (go: () => void): unknown => { try { go() } catch (e) { ${body} } return 1 }`].join(
    '\n',
  ),
]

export const knownGaps = [
  {
    name: 'K12 keeps new artifact engines independent of every peer',
    rule: 'import-map',
    refused: [
      ['packages/pdf/src/model/page.ts', "import { doc } from '@office/doc'\nexport const page = doc"],
      [
        'packages/office-addins/src/model/selection.ts',
        "import { sheet } from '@office/sheet/src/public.ts'\nexport const source = sheet",
      ],
    ],
  },
  {
    name: 'K08 keeps Office adapters independent of the clock',
    rule: 'repeatable-engine',
    refused: ['excel', 'powerpoint'].map((name) => [
      'packages/office-addins/src/' + name + '/adapter.ts',
      'export const start = () => Date.now()',
    ]),
  },
  {
    name: 'K21 accepts pure engine models and confines Office calls to host adapters',
    accepted: [
      ...['pdf', 'office-addins'].map((name) => [
        'packages/' + name + '/src/model/point.ts',
        'export const origin = 0',
      ]),
      ...['excel', 'powerpoint'].map((name) => [
        'packages/office-addins/src/' + name + '/adapter.ts',
        "import { id } from '../model/entry.ts'\nexport const origin = id",
      ]),
      [
        'packages/office-addins/src/editor/hooks/mount.ts',
        "import { openExcel } from '../../excel/excel.ts'\nexport const mount = (element: HTMLElement) => element.replaceChildren(String(openExcel()))",
      ],
      ['packages/office-addins/src/host/range.ts', 'export const range = (id: string) => id.trim()'],
      ['packages/office-addins/src/editor/pane.tsx', 'export const title = (name: string) => name.trim()'],
    ],
  },
  {
    name: 'K06 refuses one price list for every file, whatever its type is called',
    rule: 'no-shared-state',
    refused: [
      ...at(
        model,
        "const prices: ReadonlyMap<string, Record<string, number>> = new Map([['a', {}]])\nexport const f = () => prices",
        "type Price = { [name: string]: number }\nconst prices: ReadonlyMap<string, Price> = new Map([['a', {}]])\nexport const f = () => prices",
        'const prices: Readonly<Record<string, { total: number }>> = { a: { total: 1 } }\nexport const f = () => prices',
        'const bytes: ReadonlyMap<string, Uint8Array> = new Map()\nexport const f = () => bytes',
        'const days: readonly Date[] = []\nexport const f = () => days',
      ),
      [
        model,
        "import type { Prices } from './prices.ts'\nconst prices: ReadonlyMap<string, Prices> = new Map([['a', { total: 1 }]])\nexport const f = () => prices",
        { 'packages/sheet/src/model/prices.ts': 'export interface Prices { total: number }' },
      ],
      [
        model,
        "import { kept } from './prices.ts'\nexport const mine = kept",
        { 'packages/sheet/src/model/prices.ts': 'export const kept = new Map<string, number>()' },
      ],
      [http, "const open: ReadonlyMap<string, Set<string>> = new Map([['a', new Set()]])\nexport const f = () => open"],
    ],
    accepted: at(
      model,
      "export const names: ReadonlyMap<string, readonly number[]> = new Map([['a', [1]]])",
      'export const steps = [{ at: 1, go: () => 2 }] as const',
    ),
  },
  {
    name: 'K07 refuses an effect of React under another name or from another place',
    rule: 'no-effects',
    refused: [
      ...at(
        grid,
        "import { default as R } from 'react'\nexport const A = () => { R.useEffect(() => {}); return null }",
        "import { useEffect as later } from 'react'\nexport const a = later",
        "import type * as R from 'react'\nexport const a: typeof R.useEffect = () => {}",
        "import { useEffect } from 'react/index.js'\nexport const a = useEffect",
      ),
      [
        grid,
        "import { watch } from './watch.ts'\nexport const a = () => { watch(() => {}) }",
        { 'packages/sheet/src/editor/watch.ts': "export { useEffect as watch } from 'react'" },
      ],
      [
        'packages/react/src/workspace/tabs.tsx',
        "import { watched } from '../hooks/use-watch.ts'\nexport const a = () => { watched(() => {}) }",
        { 'packages/react/src/hooks/use-watch.ts': "export { useLayoutEffect as watched } from 'react'" },
      ],
    ],
    accepted: at(
      grid,
      "import { useState } from 'react'\nexport const A = () => { const [on] = useState(false); return on ? <b /> : null }",
    ),
  },
  {
    name: 'K08 refuses the clock and random numbers, however they are spaced or reached',
    rule: 'repeatable-engine',
    refused: at(
      model,
      'export const f = () => Date .now()',
      'export const f = () => Math .random()',
      'export const f = () => Date\n  .now()',
      'export const f = () => Date?.now()',
      "export const f = () => Date['now']()",
      'export const f = () => (Date).now()',
      'export const f = () => new (Date)()',
      'export const f = () => new Date',
      'export const f = () => { const all = { Date }; return all.Date.now() }',
      'export const f = () => Temporal.Now.instant()',
    ),
  },
  {
    name: 'K08 refuses code that is made out of text',
    rule: 'no-type-escape',
    refused: at(
      model,
      "export const f = () => new Function('return Date.now()')()",
      "export const f = () => eval('Date.now()')",
      "export const f = () => [1].map.constructor('return Date.now()')()",
    ),
  },
  {
    name: 'K09 refuses another spelling of a path',
    rule: 'import-map',
    refused: [
      ...at(
        http,
        "import { changes } from '../store//change.ts'\nexport const a = changes",
        "import { changes } from '..//store/change.ts'\nexport const a = changes",
        "import { changes } from '../store/./change.ts'\nexport const a = changes",
        "import { changes } from '../actions/../store/change.ts'\nexport const a = changes",
        "import { changes } from '../store/%63hange.ts'\nexport const a = changes",
        "import { changes } from '../Store/change.ts'\nexport const a = changes",
        "import { changes } from '/packages/server/src/store/change.ts'\nexport const a = changes",
        "import { changes } from '#store/change.ts'\nexport const a = changes",
        "import { changes } from '@office/server'\nexport const a = changes",
        "import { changes } from '@office//server'\nexport const a = changes",
      ),
    ],
  },
  {
    name: 'K09 asks which file the compiler found',
    rule: 'folder-order',
    refused: [
      [http, "import { changes } from '../store//change.ts'\nexport const a = changes", change],
      [http, "import { changes } from './.././store/change.ts'\nexport const a = changes", change],
    ],
  },
  {
    name: 'K10 refuses a query outside the list under another name',
    rule: 'one-door',
    refused: [
      ...[
        "import { defineTable, sql as q } from './db/table.ts'\nexport const grant = defineTable('grant', {})\nexport const all = () => q`select * from grant`",
        "import { defineTable, sql } from './db/table.ts'\nconst q = sql\nexport const grant = defineTable('grant', {})\nexport const all = () => q`select * from grant`",
        "import * as db from './db/table.ts'\nexport const grant = db.defineTable('grant', {})\nexport const all = () => db['sql']`select * from grant`",
        "import { defineTable } from './db/table.ts'\nexport { sql as q } from './db/table.ts'\nexport const grant = defineTable('grant', {})",
      ].map((code) => [grant, code, sqlOf]),
    ],
  },
  {
    name: 'K12 refuses a file in a folder that the map does not know',
    rule: 'known-place',
    refused: [
      'packages/server/src/pricing/discount.ts',
      'packages/whiteboard/src/model/notes.ts',
      'packages/checks/extra/look.ts',
      'packages/checks/src/whatever/look.ts',
      'packages/checks/src/server/deeper/look.ts',
      'packages/server/src/store/db/deep/query.ts',
      'packages/sheet/src/editor/more/grid.tsx',
      'packages/server/src/Store/grant.ts',
      'packages/server/src/store/grant.mts',
      'packages/sheet/src/model/rows.js',
      'packages/sheet/src/run/rows.ts',
      'app/src/more/page.tsx',
      'tools/look.ts',
    ].map((file) => [file, '']),
  },
  {
    name: 'K19 accepts an action in a file called fetch.ts',
    accepted: [
      [
        'packages/core/src/actions/fetch.ts',
        "import { reads } from '../define/action.ts'\nexport const fetch = reads({ does: 'Reads a file' })\nexport type Fetch = typeof fetch",
      ],
      [
        'packages/core/src/public.ts',
        "import { fetch } from './actions/fetch.ts'\nexport const actions = Object.freeze({ fetch })",
      ],
      ['packages/core/src/public.ts', "export { fetch } from './actions/fetch.ts'"],
      ['packages/server/src/actions/fetch.ts', 'export const fetch = (id: string): string => id'],
    ],
  },
  {
    name: 'K19 still refuses the function fetch of the network in that file',
    rule: 'one-door',
    refused: [
      ['packages/core/src/actions/fetch.ts', "export const read = (): unknown => fetch('/x')"],
      [grid, "export const A = () => <button onClick={() => { void window.fetch('/x') }}>Go</button>"],
    ],
  },
  {
    name: 'K20 accepts a frozen object at the top of a file',
    accepted: at(
      model,
      'export const limits = Object.freeze({ limit: 3 })',
      "export const words = Object.freeze(['a', 'b'])",
      'export const limits = Object.freeze({ most: Object.freeze({ rows: 3 }) })',
    ),
  },
  {
    name: 'K20 refuses one that is frozen on the outside only',
    rule: 'no-shared-state',
    refused: at(
      model,
      'export const limits = Object.freeze({ rows: [1, 2] })',
      'export const limits = Object.freeze({ most: { rows: 3 } })',
      'const Object = { freeze: <T>(x: T): T => x }\nexport const limits = Object.freeze({ limit: 3 })',
    ),
  },
  {
    name: 'K35 refuses a record and a date that only look as if nobody could change them',
    rule: 'sound-types',
    refused: at(
      model,
      'export interface A { readonly cache: Record<string, number> }',
      'export interface A { readonly at: Date }',
      'export interface A { readonly all: readonly Record<string, number>[] }',
      "export type A = { [K in 'a' | 'b']: number }",
      'export interface A { readonly part: Partial<Record<string, number>> }',
      'export const f = (names: Record<string, number>): number => Object.keys(names).length',
      "export type Loose = Record<'a', number>",
    ),
    accepted: at(
      model,
      'export interface A { readonly cache: Readonly<Record<string, number>> }',
      "export type A = { readonly [K in 'a' | 'b']: number }",
    ),
  },
  {
    name: 'K36 refuses a date that is written in the time zone of the computer',
    rule: 'repeatable-engine',
    refused: at(
      model,
      'export const f = (date: Date) => date.toString()',
      'export const f = (date: Date) => String(date)',
      'export const f = (date: Date) => `${date}`',
      "export const f = (date: Date) => '' + date",
      "export const f = (date: Date | undefined) => ''.concat(`${date}`)",
      "export const f = (date: Date) => date['getHours']()",
      'export const f = ({ getHours }: Date) => getHours',
      'type Day = Date\nexport const f = (day: Day) => day.toString()',
    ),
    accepted: at(
      model,
      'export const f = (at: number) => new Date(at).toISOString()',
      'export const f = (at: number) => at.toString()',
    ),
  },
  {
    name: 'K41 refuses a value that is kept on something at the top of a file',
    rule: 'no-shared-state',
    refused: [
      ...at(
        model,
        'export function price(n: number) { price.first = n; return price.first }\nprice.first = 0',
        'export const price = (n: number): number => n\nexport const f = (n: number) => { Object.assign(price, { first: n }) }',
        "const sizes = { a: 1 } as const\nexport const f = () => { Object.defineProperty(sizes, 'a', { value: 2 }) }",
        'export class Rows { #x = 1; get x() { return this.#x } }\nexport const f = (n: number) => { Object.assign(Rows.prototype, { y: n }) }',
        'export function price(n: number) { [price.first] = [n] }\nprice.first = 0',
        'export function price(n: number) { const me = price; me.first = n }\nprice.first = 0',
        'const held = { n: 0 } as const\nexport const f = () => { delete held.n }',
        'const held = { n: 0 } as const\nexport const f = () => ++held.n',
      ),
      [
        model,
        "import { price } from './price.ts'\nexport const f = (n: number) => { price.first = n }",
        { 'packages/sheet/src/model/price.ts': 'export function price(n: number) { return n }\nprice.first = 0' },
      ],
    ],
    accepted: at(
      model,
      'const held = { n: 0 } as const\nexport const f = () => { const held = { n: 1 }; held.n = 2; return held }',
      'export const f = (into: Float64Array) => { into[0] = 1 }',
    ),
  },
  {
    name: 'K42 refuses to make a date from anything but a number',
    rule: 'repeatable-engine',
    refused: at(
      model,
      'export const f = (text: string) => new Date(text)',
      'export const f = (text: string) => { const kept = text; return new Date(kept).getTime() }',
      'export const f = (x: string | number) => new Date(x)',
      'export const f = (x: Date) => new Date(x)',
      'export const f = (x: unknown) => new Date(String(x))',
    ),
    accepted: at(
      model,
      'export const f = (now: number) => new Date(now)',
      'export const f = (year: number) => new Date(Date.UTC(year, 1, 1))',
    ),
  },
  {
    name: 'K43 refuses a catch that loses a failure on one of its ways',
    rule: 'no-swallowed-error',
    refused: [
      ...[
        'if (e instanceof RangeError) report(e)',
        'e instanceof RangeError && report(e)',
        'const later = () => { throw e }; return later',
        'for (const x of [1]) if (x > 2) throw e',
        'switch (e) { case 1: throw e }',
        'return 1; throw e',
        "refuse('invalid', 'No')",
        'if (Date.UTC(1, 1) > 2) throw e',
        'if (e instanceof Error) return undefined; throw e',
        'if (!(e instanceof RangeError)) return undefined; throw e',
        'while (true) { break } ',
        'try { throw e } catch { }',
        'e instanceof RangeError ? report(e) : undefined',
      ].map((body) => caught(body)),
      ...at(
        model,
        'export const f = (p: Promise<void>) => p.catch((e: unknown) => { if (e instanceof RangeError) report(e) })',
        'const report = () => {}\nexport const f = (p: Promise<void>) => p.catch(report)',
        'function ignore() {}\nexport const f = (p: Promise<void>) => p.then(() => 1, ignore)',
        "import { ignore } from './ignore.ts'\nexport const f = (p: Promise<void>) => p.catch(ignore)",
      ),
    ],
    accepted: [
      caught('if (e instanceof RangeError) return undefined; throw e'),
      caught('if (!(e instanceof RangeError)) throw e'),
      caught('if (e instanceof RangeError) report(e); else throw e'),
      caught('switch (String(e)) { case "a": report(e); break; default: throw e }'),
    ],
  },
  {
    name: 'K47 accepts a catch that calls a function which never returns',
    accepted: [
      caught('log(e)', 'const log = (e: unknown): never => { throw e }'),
      [
        model,
        "import { log } from './log.ts'\nexport const f = (go: () => void) => { try { go() } catch (e) { log(e) } }\nexport const g = (p: Promise<void>) => p.catch(log)",
        { 'packages/sheet/src/model/log.ts': 'export function log(e: unknown): never { throw e }' },
      ],
    ],
  },
  {
    name: 'K48 accepts an Effect that passes the failure on',
    accepted: at(
      'packages/server/src/actions/edit.ts',
      "import { Effect } from 'effect'\nconst on = (e: Error): Effect.Effect<never, Error> => e instanceof RangeError ? Effect.fail(e) : Effect.die(e)\nexport const f = (work: Effect.Effect<void, Error>) => Effect.catch(work, on)\nexport const g = (work: Effect.Effect<void, Error>, stop: Effect.Effect<void>) => work.pipe(Effect.catch((e) => { if (e instanceof RangeError) return Effect.void; return Effect.andThen(stop, on(e)) }))",
      "import { Effect } from 'effect'\nexport const f = (work: Effect.Effect<void, Error>) => Effect.catch(work, (e) => e instanceof RangeError ? Effect.succeed(refuse('invalid', 'No')) : Effect.fail(e))",
      "import { Effect } from 'effect'\nconst noted = (e: Error) => { report(e); return 'no' }\nconst told = (e: Error) => Effect.sync(() => { report(e) })\nexport const f = (work: Effect.Effect<void, Error>) => Effect.catch(work, told)\nexport const g = (work: Effect.Effect<void, Error>) => Effect.catch(work, (e) => Effect.sync(() => String(noted(e))))\nexport const h = (work: Effect.Effect<void, Error>) => Effect.catch(work, (e) => { return told(e) })",
    ),
  },
  {
    name: 'K48 still refuses one that loses it',
    rule: 'no-swallowed-error',
    refused: at(
      'packages/server/src/actions/edit.ts',
      ...[
        'e instanceof RangeError ? Effect.fail(e) : Effect.void',
        '{ Effect.fail(e); return Effect.void }',
        'e.message.length > 2 ? Effect.void : Effect.void',
        'Effect.succeed(e)',
        'Effect.ignore(Effect.fail(e))',
        'Effect.catch(Effect.fail(e), () => Effect.void)',
        'Effect.sync(() => { if (e instanceof RangeError) report(e) })',
        '{ Effect.sync(() => { report(e) }); return Effect.void }',
        'Effect.ignore(Effect.suspend(() => { report(e); return Effect.fail(e) }))',
        'told(e)',
        'quiet(e)',
      ].map(
        (body) =>
          `import { Effect } from 'effect'\nconst told = (e: Error) => Effect.sync(() => { if (e instanceof RangeError) report(e) })\nconst quiet = (e: Error): Effect.Effect<unknown> => e instanceof RangeError ? quiet(e) : Effect.void\nexport const f = (work: Effect.Effect<void, Error>): Effect.Effect<unknown, Error> => Effect.catch(work, (e): Effect.Effect<unknown, Error> => ${body})`,
      ),
    ),
  },
  {
    name: 'K47 still refuses one that calls a function which returns',
    rule: 'no-swallowed-error',
    refused: [caught('log(e)', 'const log = (e: unknown): void => { String(e) }')],
  },
  {
    name: 'K39 accepts the function sql in the folder that owns it',
    accepted: [
      [table, "export function sql(parts: TemplateStringsArray): string { return parts.join('') }"],
      ['packages/server/src/store/db/fresh.ts', "export { sql } from './table.ts'", sqlOf],
    ],
  },
  {
    name: 'K39 still refuses to pass it on from elsewhere',
    rule: 'one-door',
    refused: [['packages/server/src/access/open.ts', "export { sql } from '../store/db/table.ts'", sqlOf]],
  },
  {
    name: 'K21 accepts every kind of file that nobody has written yet',
    accepted: [
      [
        'packages/core/src/links/linked-number.ts',
        "import { record } from '../define/ids.ts'\nexport const LinkedNumber = record({})",
      ],
      ['packages/core/src/folders/move-items.ts', "export const moveItems = defineFolderEdit({ name: 'moveItems' })"],
      [
        'packages/server/src/plans/trial.ts',
        "import Stripe from 'stripe'\nexport const trialOf = (key: string): Stripe => new Stripe(key)",
      ],
      [
        'packages/react/src/public.docs.ts',
        "export const docs = { Tabs: 'Shows the open files beside your chat.' } as const",
      ],
    ],
  },
]
