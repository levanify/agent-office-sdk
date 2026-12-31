// node experiments/typescript/run.mjs
// 1. Does each compiler option earn its place? Its example must compile without it and be refused with it.
// 2. What still goes wrong with every option on? Each program here compiles, runs, and gives a wrong answer.
//    Then it says who stops it: one of our own rules, which is run on it here, a rule of Oxlint, which is named, or nobody.
import { here, parse, problems, transpile, tsVersion } from '../core-types/compiler.mjs'
import { check, rules } from '../agent-rules/rules.mjs'

let bad = 0
const judge = (ok, text) => { if (!ok) bad++; console.log(`  ${ok ? 'holds  ' : 'PROBLEM'}  ${text}`) }
const errors = (code, options, name = '/x/a.ts') => problems({ [name]: code, '/x/b.ts': 'export interface Kind { a: 1 }\nexport const kind = 1' }, options).filter((e) => e.file === name || e.file === undefined)

const options = [
  ['strict', 'export const f = (x: string | null) => x.length', 'A missing value is used as if it were there', { strict: false, exactOptionalPropertyTypes: false }],
  ['noUncheckedIndexedAccess', 'export const f = (rows: readonly number[]) => rows[99].toFixed()', 'Row 99 of a list that has 3'],
  ['exactOptionalPropertyTypes', 'export const f = (): { label?: string } => ({ label: undefined })', '"No label" and "label is undefined" are different once saved'],
  ['noPropertyAccessFromIndexSignature', 'export const f = (names: { readonly [name: string]: number }) => names.Revenu', 'A misspelled name in a list of names'],
  ['noImplicitReturns', 'export function f(kind: string) { if (kind === "a") return 1 }', 'One path forgets to answer'],
  ['noFallthroughCasesInSwitch', 'export function f(n: number) { let r = 0; switch (n) { case 1: r = 1; case 2: r = 2 } return r }', 'One case runs into the next'],
  ['noImplicitOverride', 'class A { save() {} }\nexport class B extends A { save() {} }', 'A method replaces another without saying so'],
  ['allowUnreachableCode', 'export function f() { return 1; f() }', 'Code that can never run', { allowUnreachableCode: true }],
  ['allowUnusedLabels', 'export function f(age: number) { if (age > 1) { verified: true } return age }', 'A forgotten return that reads as a label', { allowUnusedLabels: true }],
  ['noUnusedLocals', 'export function f(a: number) { const total = a * 2; return a }', 'A result that nobody uses, so probably the wrong one is returned'],
  ['noUnusedParameters', 'export const f = (price: number, volume: number) => price', 'An input that is ignored'],
  ['noUncheckedSideEffectImports', "import './not-there.css'\nexport const a = 1", 'A file that does not exist', { noUncheckedSideEffectImports: false }],
  ['erasableSyntaxOnly', 'export enum Side { Left, Right }', 'Syntax that makes code of its own. Node and other tools only remove types'],
  ['verbatimModuleSyntax', "import { Kind } from './b.ts'\nexport const f = (k: Kind) => k.a", 'An import that looks like code and is only a type'],
  ['isolatedModules', "export { Kind } from './b.ts'", 'Passing on a type in a way that a tool for one file cannot see', { isolatedModules: false, verbatimModuleSyntax: false }],
  ['types and lib', 'export const f = () => document.title', 'An engine that reaches for the browser', { lib: ['es2025', 'dom'] }],
]
console.log(`TypeScript ${tsVersion}\n\nEach option, with the mistake it stops`)
for (const [name, code, stops, without = { [name]: false }] of options) { const on = errors(code), off = errors(code, without); judge(on.length > 0 && off.length === 0, `${name}: ${stops}${on.length ? '' : ' (not refused)'}${off.length ? ` (refused without it too: ${off[0].text.slice(0, 90)})` : ''}`) }

// Each program ends by exporting `wrong`: true when the types were wrong about what really happened.
const us = (rule) => ({ us: rule }), ox = (...rules) => ({ ox: rules }), structure = (how) => ({ structure: how }), nobody = (why) => ({ nobody: why })
const holes = [
  ['Outside data gets any type you like', 'export const f = (s: string): { total: number } => JSON.parse(s)\nexport const wrong = typeof f("{}").total !== "number"', us('no-type-escape')],
  ['A reply from the network is anything', 'const reply = { json: (): any => ({ totl: 1 }) }, o: { readonly total: number } = reply.json()\nexport const wrong = o.total === undefined', ox('no-unsafe-assignment')],
  ['Array.isArray makes a list of anything', 'const f = (x: unknown): string => Array.isArray(x) ? x[0] : ""\nexport const wrong = typeof f([5]) !== "string"', ox('no-unsafe-return')],
  ['Your own type guard is believed, whatever it checks', 'const isText = (x: unknown): x is string => x !== null\nconst f = (x: unknown) => isText(x) ? x : ""\nexport const wrong = typeof f(5) !== "string"', us('no-type-escape')],
  ['Text is added to a number through a cast', 'const f = (x: unknown) => (x as number) + 1\nexport const wrong = typeof f("5") !== "number"', us('no-type-escape')],
  ['A method accepts less than it promises', 'interface Shape { readonly name: string }\ninterface Circle extends Shape { readonly radius: number }\ninterface Painter { paint(shape: Shape): number }\nconst circles: Painter = { paint: (c: Circle) => c.radius }\nexport const wrong = Number.isNaN(circles.paint({ name: "square" }) * 1)', us('sound-types'), 'interface Shape { readonly name: string }\ninterface Circle extends Shape { readonly radius: number }\ninterface Painter { readonly paint: (shape: Shape) => number }\nexport const circles: Painter = { paint: (c: Circle) => c.radius }'],
  ['A readonly value is changed through another name', 'interface Cell { readonly value: number }\ninterface Loose { value: number }\nconst cell: Cell = { value: 1 }, other: Loose = cell\nother.value = 99\nexport const wrong = cell.value !== 1', us('sound-types'), 'interface Cell { readonly value: number }\nexport const f = (cell: Cell) => { cell.value = 99 }'],
  ['A list of dogs receives a cat', 'interface Animal { readonly name: string }\ninterface Dog extends Animal { readonly bark: string }\nconst dogs: Dog[] = [], add = (animals: Animal[]) => { animals.push({ name: "cat" }) }\nadd(dogs)\nexport const wrong = dogs.some((d) => d.bark === undefined)', us('sound-types'), 'interface Animal { readonly name: string }\nexport const add = (animals: readonly Animal[]) => { animals.push({ name: "cat" }) }'],
  ['A check is forgotten after a call', 'interface Box { value?: string }\nconst box: Box = { value: "x" }, clear = () => { delete box.value }\nconst f = (): string => { if (box.value === undefined) return ""; clear(); return box.value }\nexport const wrong = f() === undefined', us('sound-types')],
  ['Several signatures, and a body that keeps none of them', 'function f(x: string): string\nfunction f(x: number): number\nfunction f(x: string | number): string | number { return typeof x === "string" ? 1 : "a" }\nexport const wrong = typeof f("a") !== "string"', us('sound-types')],
  ['Something is declared and does not exist', 'declare const settings: { readonly rate: number } | undefined\nexport let wrong = false\ntry { settings?.rate } catch { wrong = true }', us('sound-types')],
  ['Zero counts as missing', 'const f = (amount: number | undefined) => amount ? amount : "missing"\nexport const wrong = f(0) === "missing"', ox('strict-boolean-expressions')],
  ['Zero is replaced by the default', 'const f = (rate: number | undefined) => rate || 0.05\nexport const wrong = f(0) === 0.05', ox('prefer-nullish-coalescing', 'strict-boolean-expressions')],
  ['Numbers are sorted as text', 'export const wrong = [10, 9, 1].sort().join() !== "1,9,10"', ox('require-array-sort-compare')],
  ['An object inside a sentence', 'const total = { value: 5 }\nexport const wrong = `Revenue was ${total}`.includes("[object Object]")', ox('restrict-template-expressions', 'no-base-to-string')],
  ['Saving, and nobody waits for it', 'let saved = false\nconst save = async () => { await null; saved = true }, f = () => { save(); return "saved" }\nexport const wrong = f() === "saved" && !saved', ox('no-floating-promises')],
  ['A slow function where nobody waits', 'const run = (job: () => void) => { job(); return "done" }\nlet saved = false\nexport const wrong = run(async () => { await null; saved = true }) === "done" && !saved', ox('no-misused-promises', 'strict-void-return')],
  ['A method loses its object', 'class Book { total = 5; read() { return this?.total } }\nconst { read } = new Book()\nexport const wrong = read() === undefined', ox('unbound-method')],
  ['A new kind is added, and one list of cases forgets it', 'type Kind = "row" | "column" | "sheet"\nconst f = (k: Kind) => { let name = ""; switch (k) { case "row": name = "Row"; break; case "column": name = "Column"; break } return name }\nexport const wrong = f("sheet") === ""', ox('switch-exhaustiveness-check')],
  ['A class is copied with ..., and loses its methods', 'class Money { constructor(amount: number) { this.amount = amount } readonly amount: number; show() { return `${this.amount}` } }\nconst copy: { readonly amount: number; readonly show?: () => string } = { ...new Money(5) }\nexport const wrong = copy.show === undefined', ox('no-misused-spread')],
  ['Two classes that look alike are taken for each other', 'class Draft { readonly id: string; constructor(id: string) { this.id = id } }\nclass Approved { readonly id: string; constructor(id: string) { this.id = id } }\nconst run = (a: Approved) => a instanceof Approved\nexport const wrong = !run(new Draft("d"))', structure('Every class that stands for a right or a check has a # field. Then only the real one fits')],
  ['A misspelled option, passed by name', 'interface Look { readonly colour?: string; readonly width?: number }\nconst f = (look: Look) => look.width ?? 1, mine = { colour: "red", widht: 3 }\nexport const wrong = f(mine) !== 3', nobody('TypeScript checks extra fields only where the object is written. Where it matters, our schemas are closed and refuse it when it runs. Inside the code, optional fields are kept few')],
  ['An optional field that holds something else', 'const made = { name: "x", size: "big" }, named: { readonly name: string } = made, sized: { readonly name: string; readonly size?: number } = named\nexport const wrong = typeof sized.size !== "number"', nobody('The middle step hides the field. Rare, and possible only between types of our own')],
  ['A number that is not one', 'const f = (a: number, b: number): number => a / b\nexport const wrong = !Number.isFinite(f(0, 0))', structure('Amounts have a type of their own, which only a schema can make, and it refuses these')],
]
const everything = (lib) => problems({ [`${here}/x.ts`]: "import { Schema } from 'effect'\nexport const a: Schema.Codec<string> = Schema.String" }, { skipLibCheck: false, lib }).length
judge(everything(['es2025']) > 0 && everything(['es2025', 'dom']) === 0, 'skipLibCheck: the declarations of other people name the browser. An engine cannot check them, and the app can')
console.log('\nPrograms that every option accepts, and that go wrong')
const count = { us: 0, ox: 0, structure: 0, nobody: 0 }
for (const [name, code, by, fixed] of holes) {
  const found = errors(code, { noUnusedLocals: false })
  if (found.length) { judge(false, `${name}: the compiler refuses it: ${found[0].text.slice(0, 160)}`); continue }
  const exports = {}; new Function('exports', transpile(code, { fileName: 'a.ts', compilerOptions: { target: 12, module: 1 } }))(exports)
  const kind = Object.keys(by)[0], hits = by.us ? check(parse('packages/sheet/src/model/x.ts', code), { file: 'packages/sheet/src/model/x.ts' }, rules.filter((r) => r.id === by.us)) : []
  count[kind]++
  if (fixed && errors(fixed).length === 0) judge(false, `${name}: written as our rule asks, the compiler still accepts it`)
  judge(exports.wrong === true && (!by.us || hits.length > 0), `${name}${exports.wrong === true ? '' : ' (nothing went wrong)'}. ${by.us ? (hits.length ? `Refused by our ${by.us}` : `NOT refused by ${by.us}`) : by.ox ? `Oxlint: ${by.ox.join(', ')}` : by.structure ? `Structure: ${by.structure}` : `Nobody: ${by.nobody}`}`)
}
console.log(`\n${options.length} options, ${holes.length} programs: ${count.us} refused by our own rules, ${count.ox} left to Oxlint, ${count.structure} solved by how the code is built, ${count.nobody} that nothing stops. ${bad} problems`)
process.exitCode = bad ? 1 : 0
