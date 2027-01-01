// node experiments/core-types/scale.mjs
// How long the compiler takes as artifact types and edits are added. Any error in the code stops it, so a fast answer is never an empty one.
import { execFileSync } from 'node:child_process'
import { cpSync, mkdirSync, mkdtempSync, readFileSync, symlinkSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { here, modules, strictest, tsVersion } from './compiler.mjs'

/** One package: an artifact type with many edits. `declared` writes the public type of each edit, as our rule requires. */
const source = (t, each, declared) => `import { Schema } from 'effect'
import { UserText, defineEdit, defineType, placeOf, record, refuse, undoWith, type Edit } from '../src/core.ts'
import { RowId } from '../src/sheet.ts'
export interface Reader { readonly type${t}: true; readonly ok: boolean }
export interface Writer extends Reader { set(row: RowId, text: UserText): void }
const read = Schema.decodeUnknownSync
type Plain = { readonly row: RowId }
declare const base: Edit<Reader, Writer, 'base', Plain, Plain>
${Array.from({ length: each }, (_, e) => `
const in${e} = record({ row: RowId, text: UserText, note${e}: UserText, kind: Schema.Literals(['a', 'b']) })
export const edit${e}${declared ? `: Edit<Reader, Writer, 't${t}e${e}', typeof in${e}.Type, typeof in${e}.Type>` : ''} = defineEdit<Reader, Writer>()({
  name: 't${t}e${e}', version: 1, role: 'editor', input: in${e}, stored: in${e}, refuses: ['unsupported'], resolve: (_s, i) => i,
  check: (s) => s.ok ? undefined : refuse('unsupported', 'x'), touches: (_s, i) => [{ writes: placeOf(i.row), what: 'content' }],
  apply: (s, i) => { s.set(i.row, i.text); return undoWith(base, { row: i.row }) }, example: { row: read(RowId)('r_1'), text: read(UserText)('x'), note${e}: read(UserText)('y'), kind: 'a' } })`).join('\n')}
export const type${t} = defineType<Reader, Writer>()({ name: 'type${t}', edits: [${Array.from({ length: each }, (_, e) => `edit${e}`).join(', ')}], inverses: [], open: () => { throw 0 }, save: () => new Uint8Array(), overlaps: () => false })`
const office = (types) => `import { Schema } from 'effect'
import { createOffice, ArtifactId, Revision, UserText } from '../src/core.ts'
import { RowId } from '../src/sheet.ts'
${Array.from({ length: types }, (_, t) => `import { type${t} } from './type${t}.ts'`).join('\n')}
const read = Schema.decodeUnknownSync
const file = await createOffice({ types: { ${Array.from({ length: types }, (_, t) => `type${t}`).join(', ')} } }).open('type1', read(ArtifactId)('a_1'))
file?.edit(read(Revision)(1), [{ edit: 't1e3', row: read(RowId)('r_1'), text: read(UserText)('x'), note3: read(UserText)('x'), kind: 'a' }])
// @ts-expect-error another type's edit
file?.edit(read(Revision)(1), [{ edit: 't0e3', row: read(RowId)('r_1'), text: read(UserText)('x'), note3: read(UserText)('x'), kind: 'a' }])`


const root = mkdtempSync(join(tmpdir(), 'agent-office-scale-')); cpSync(join(here, 'src'), join(root, 'src'), { recursive: true }); symlinkSync(modules, join(root, 'node_modules')); writeFileSync(join(root, 'package.json'), '{"type":"module"}')
function compile(name, files, options = {}) {
  const folder = join(root, name); mkdirSync(folder, { recursive: true }); for (const [f, text] of Object.entries(files)) writeFileSync(join(folder, f), text)
  writeFileSync(join(folder, 'tsconfig.json'), JSON.stringify({ compilerOptions: { ...strictest, noUnusedLocals: false, noUnusedParameters: false, rootDir: '..', ...options }, include: ['*.ts'] }))
  let out; try { out = execFileSync(process.execPath, [join(modules, 'typescript/bin/tsc'), '-p', folder, '--extendedDiagnostics', '--pretty', 'false'], { encoding: 'utf8', timeout: 50_000, maxBuffer: 1e8 }) } catch (e) { throw new Error(`${name}: ${e.killed ? 'stopped after 50 s' : (e.stdout || e.message).slice(0, 500)}`) }
  return { seconds: /Total time:\s+([\d.]+)s/.exec(out)[1], memory: Math.round(Number(/Memory used:\s+(\d+)K/.exec(out)[1]) / 1000) }
}
const show = (label, { seconds, memory }) => console.log(`${label.padEnd(62)} ${seconds} s, ${memory} MB`)
const whole = (types, each, declared) => Object.fromEntries([...Array.from({ length: types }, (_, t) => [`type${t}.ts`, source(t, each, declared)]), ['office.ts', office(types)]])
/** What other packages see once each one is built. The compiler writes the declarations itself. */
function built(types, each, declared) {
  const out = join(root, `out-${each}-${declared}`); compile(`one-${each}-${declared}`, { 'type0.ts': source(0, each, declared) }, { noEmit: false, emitDeclarationOnly: true, outDir: out })
  const text = readFileSync(join(out, `one-${each}-${declared}/type0.d.ts`), 'utf8')
  return { size: text.length, files: Object.fromEntries([...Array.from({ length: types }, (_, t) => [`type${t}.d.ts`, text.replaceAll('type0', `type${t}`).replaceAll('t0e', `t${t}e`)]), ['office.ts', office(types)]]) }
}
console.log(`TypeScript ${tsVersion}. A type has 30 or 100 edits. The plan has 116 edits in all.`)
for (const declared of [false, true]) {
  const how = declared ? 'types written out' : 'types inferred'
  show(`one package of 100 edits, ${how}`, compile(`alone-${declared}`, { 'type0.ts': source(0, 100, declared) }))
  for (const [types, each] of [[10, 30], [30, 30], [30, 100]]) show(`everything in one go, ${how}, ${types} x ${each}`, compile(`all-${types}-${each}-${declared}`, whole(types, each, declared)))
  for (const [types, each] of [[30, 100], [100, 100]]) { const app = built(types, each, declared); show(`the app with ${types} built packages of ${each}, ${how}`, compile(`app-${types}-${each}-${declared}`, app.files)) }
}
