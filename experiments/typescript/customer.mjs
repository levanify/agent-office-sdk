// node experiments/typescript/customer.mjs
// A customer builds on our packages with their own TypeScript, which may be older and less strict than ours.
// So we build the declarations as we would publish them, and compile a small customer project against them with three versions.
import { execFileSync } from 'node:child_process'
import { cpSync, mkdirSync, mkdtempSync, readdirSync, symlinkSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { here, modules, strictest } from '../core-types/compiler.mjs'

const root = mkdtempSync(join(tmpdir(), 'agent-office-customer-')), put = (name, text) => { mkdirSync(join(root, name, '..'), { recursive: true }); writeFileSync(join(root, name), typeof text === 'string' ? text : JSON.stringify(text)) }
const tsc = (bin, folder) => { try { execFileSync(process.execPath, [join(modules, bin, 'bin/tsc'), '-p', join(root, folder), '--pretty', 'false'], { encoding: 'utf8' }); return [] } catch (e) { return e.stdout.trim().split('\n') } }
cpSync(join(here, 'src'), join(root, 'src'), { recursive: true }); symlinkSync(modules, join(root, 'node_modules')); put('package.json', { type: 'module' })
put('build/tsconfig.json', { compilerOptions: { ...strictest, noEmit: false, emitDeclarationOnly: true, allowImportingTsExtensions: false, rewriteRelativeImportExtensions: true, rootDir: '../src', outDir: '../published' }, include: ['../src'] })
const built = tsc('typescript', 'build'); if (built.length) { console.log(built.slice(0, 5).join('\n')); process.exit(1) }
console.log(`Built the declarations of ${readdirSync(join(root, 'published')).length} files with TypeScript 7.1.2\n`)

put('right/app.ts', `import { Schema } from 'effect'
import { ArtifactId, Revision, createOffice } from '../published/core.js'
import { RowId, sheet } from '../published/sheet.js'
const file = await createOffice({ types: { sheet } }).open('sheet', Schema.decodeUnknownSync(ArtifactId)('a_1'))
file?.edit(Schema.decodeUnknownSync(Revision)(1), [{ edit: 'deleteRows', rows: [Schema.decodeUnknownSync(RowId)('r_1')] }])
export {}`)
put('wrong/app.ts', `import { Schema } from 'effect'
import { ArtifactId, Revision, createOffice } from '../published/core.js'
import { sheet } from '../published/sheet.js'
const file = await createOffice({ types: { sheet } }).open('sheet', Schema.decodeUnknownSync(ArtifactId)('a_1'))
file?.edit(Schema.decodeUnknownSync(Revision)(1), [{ edit: 'deleteRows', rows: ['C14'] }])
export {}`)
let problems = 0
for (const [bin, version] of [['typescript-5', '5.9.3'], ['typescript-6', '6.0.3'], ['typescript', '7.1.2']]) for (const [how, options] of [['as strict as ours', { exactOptionalPropertyTypes: true, noUncheckedIndexedAccess: true, skipLibCheck: false }], ['with only strict on', { skipLibCheck: false }], ['not strict', { strict: false, skipLibCheck: true }]]) {
  for (const kind of ['right', 'wrong']) put(`${kind}/tsconfig.json`, { compilerOptions: { strict: true, target: 'es2023', lib: ['es2023', 'dom', 'esnext.disposable'], module: 'esnext', moduleResolution: 'bundler', noEmit: true, types: [], ...options }, include: ['app.ts'] })
  const right = tsc(bin, 'right'), wrong = tsc(bin, 'wrong'), ok = right.length === 0 && wrong.length > 0 && wrong.every((l) => !l.startsWith('../published') && !l.includes('published/'))
  if (!ok) problems++
  console.log(`  ${ok ? 'holds  ' : 'PROBLEM'}  TypeScript ${version}, ${how}: correct use compiles${right.length ? ` NOT: ${right.slice(0, 3).join(' | ').slice(0, 500)}` : ''}, an address in place of a row ID is refused${wrong.length ? '' : ' NOT'}`)
}
console.log(`\n${problems} problems`); process.exitCode = problems ? 1 : 0
