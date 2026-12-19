import { execFile } from 'node:child_process'
import { access, cp, mkdir, readdir, readFile, rm, writeFile } from 'node:fs/promises'
import { dirname, join, relative, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { promisify } from 'node:util'
import { script, withJs } from './compile.mjs'
import { thirdParty } from './third-party.mjs'

const run = promisify(execFile), root = fileURLToPath(new URL('..', import.meta.url)), out = join(root, 'packaging/dist'), version = '0.1.0'
const names = ['core', 'ooxml', 'draw', 'sheet', 'deck', 'doc', 'server', 'react']
const about = {
  core: 'Edits, changes, undo and the actions of Agent Office', ooxml: 'Reads and writes the parts of Office files', draw: 'Fonts, text, shapes and charts', sheet: 'Spreadsheets: the engine and the editor', deck: 'Decks: the engine',
  doc: 'Documents: the engine', server: 'The server: files, access, history, live editing, HTTP and MCP', react: 'The workspace as a React component',
}
const extra = { draw: ['fonts'], server: ['migrations'] }
const isTest = (file) => /(\.test|\.cases|-cases\.data)\.tsx?$/.test(file), exists = (path) => access(path).then(() => true, () => false)
const inside = async (folder) => (await readdir(folder, { recursive: true, withFileTypes: true })).filter((f) => f.isFile()).map((f) => join(f.parentPath, f.name)).sort()

async function declarations() {
  const folder = join(out, 'types'), config = join(out, 'tsconfig.json')
  await writeFile(config, JSON.stringify({
    extends: '../../tsconfig.base.json', include: names.map((n) => `../../packages/${n}/src`), exclude: ['../../**/*.test.ts', '../../**/*.test.tsx', '../../**/*.cases.ts'],
    compilerOptions: { types: ['node'], typeRoots: ['../../node_modules/@types'], lib: ['es2025', 'dom', 'dom.iterable'], jsx: 'react-jsx', noUnusedLocals: false, noUnusedParameters: false, noEmit: false, declaration: true, emitDeclarationOnly: true, rootDir: '../..', outDir: './types' },
  }))
  await run(process.execPath, ['node_modules/typescript/bin/tsc', '-p', config, '--pretty', 'false'], { cwd: root, maxBuffer: 1e8 }).catch((error) => { throw new Error(`The types have mistakes, so nothing is packed:\n${error.stdout}`) })
  return folder
}
async function look(file) {
  const text = await readFile(join(root, file), 'utf8'), parts = []
  for (const line of text.split('\n')) {
    const [, name, entry] = /^@import "@office\/(\w+)\/([\w.-]+)";$/.exec(line) ?? []
    if (name === undefined) { parts.push(line); continue }
    const { exports } = JSON.parse(await readFile(join(root, `packages/${name}/package.json`), 'utf8'))
    parts.push(await look(join(`packages/${name}`, exports[`./${entry}`])))
  }
  return parts.join('\n')
}
async function checkPaths(folder) {
  for (const file of await inside(folder)) {
    if (!/\.(js|d\.ts)$/.test(file)) continue
    const text = await readFile(file, 'utf8')
    for (const [, , to] of text.matchAll(/(?:\bfrom|\bimport|new URL\()\s*\(?\s*(['"])(\.{1,2}\/[^'"]+)\1/g)) {
      const at = resolve(dirname(file), to), there = file.endsWith('.d.ts') ? at.replace(/\.js$/, '.d.ts') : at
      if (!to.endsWith('/') && !await exists(there)) throw new Error(`${relative(out, file)} points to ${to}, which is not in the package`)
    }
  }
}
const inDist = (path) => path.replace(/^\.\/src\//, './dist/')
const entryOf = (path) => (path.endsWith('.css') ? { types: `${inDist(path)}.d.ts`, default: inDist(path) } : { types: inDist(path).replace(/\.tsx?$/, '.d.ts'), default: inDist(path).replace(/\.tsx?$/, '.js') })
function card(name, { exports, dependencies }) {
  const { react, ...others } = dependencies, isEngine = react !== undefined && name !== 'react'
  return {
    name: `@office/${name}`, version, description: about[name], private: true, license: 'UNLICENSED', type: 'module', engines: { node: '>=22.12' },
    exports: { ...Object.fromEntries(Object.entries(exports).map(([entry, path]) => [entry, entryOf(path)])), './package.json': './package.json' }, ...(name === 'server' ? { bin: { 'office-signing-key': 'bin/signing-key.mjs' } } : {}),
    dependencies: Object.fromEntries(Object.entries(others).map(([dependency, wants]) => [dependency, wants === 'workspace:*' ? version : wants])),
    ...(react === undefined ? {} : { peerDependencies: { react: '^19.2.0' } }), ...(isEngine ? { peerDependenciesMeta: { react: { optional: true } } } : {}),
  }
}
async function build(name, types) {
  const from = `packages/${name}`, to = join(out, 'packages', name)
  for (const file of await inside(join(root, from, 'src'))) {
    const path = relative(join(root, from, 'src'), file), target = join(to, 'dist', path)
    if (isTest(path) || path.endsWith('.d.ts') || path.endsWith('.md')) continue
    await mkdir(dirname(target), { recursive: true })
    if (path.endsWith('.css')) {
      await writeFile(target, await look(join(from, 'src', path)))
      await writeFile(`${target}.d.ts`, 'export {}\n')
      continue
    }
    if (!/\.tsx?$/.test(path)) throw new Error(`Nobody has said how ${from}/src/${path} gets into the package`)
    await writeFile(target.replace(/\.tsx?$/, '.js'), await script(join(from, 'src', path)))
    await writeFile(target.replace(/\.tsx?$/, '.d.ts'), withJs(await readFile(join(types, from, 'src', path.replace(/\.tsx?$/, '.d.ts')), 'utf8')))
  }
  if (name === 'draw') {
    await writeFile(join(to, 'dist/emscripten.d.ts'), 'interface EmscriptenModule {}\n')
    const face = join(to, 'dist/fonts/font-face.d.ts')
    await writeFile(face, `/// <reference path="../emscripten.d.ts" />\n${await readFile(face, 'utf8')}`)
  }
  for (const folder of extra[name] ?? []) await cp(join(root, from, folder), join(to, folder), { recursive: true })
  if (name === 'server') {
    for (const part of ['index.html', 'in-chat.html', 'assets']) await cp(join(root, 'app/dist', part), join(to, 'app', part), { recursive: true })
    await cp(join(root, 'packaging/signing-key.mjs'), join(to, 'bin/signing-key.mjs'))
  }
  await cp(join(root, from, 'README.md'), join(to, 'README.md'))
  await cp(join(out, 'THIRD-PARTY-LICENCES.txt'), join(to, 'THIRD-PARTY-LICENCES.txt'))
  await writeFile(join(to, 'package.json'), `${JSON.stringify(card(name, JSON.parse(await readFile(join(root, from, 'package.json'), 'utf8'))), undefined, 2)}\n`)
  await checkPaths(to)
}

if (!await exists(join(root, 'app/dist/in-chat.html'))) throw new Error('The app is not built yet. Run pnpm --filter @office/app build first')
for (const part of ['packages', 'types', 'archives']) await rm(join(out, part), { recursive: true, force: true })
await mkdir(join(out, 'archives'), { recursive: true })
await writeFile(join(out, 'THIRD-PARTY-LICENCES.txt'), await thirdParty(root))
const types = await declarations()
for (const name of names) await build(name, types)
for (const name of names) await run('npm', ['pack', '--pack-destination', join(out, 'archives')], { cwd: join(out, 'packages', name), maxBuffer: 1e8 })
for (const part of ['types', 'tsconfig.json']) await rm(join(out, part), { recursive: true })
process.stdout.write(`Packed ${names.length} packages into ${relative(process.cwd(), join(out, 'archives'))}\n`)
