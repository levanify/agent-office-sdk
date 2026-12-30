import { execFile } from 'node:child_process'
import { rmSync } from 'node:fs'
import { access, cp, mkdir, readdir, readFile, rm, writeFile } from 'node:fs/promises'
import { dirname, join, relative, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { promisify } from 'node:util'
import { about } from './about.ts'
import { script, withJs } from './compile.mjs'
import { buildEngine } from './engine.mjs'
import { version } from './image-tag.mjs'
import { compilerConfig, stopAtStrangers } from './only-this-copy.mjs'
import { publicPackages, thirdParty } from './third-party.mjs'

const run = promisify(execFile),
  root = fileURLToPath(new URL('..', import.meta.url)),
  out = join(root, 'packaging/dist')
const names = await publicPackages(root)
for (const name of names)
  if (!Object.hasOwn(about, name)) throw new Error('Describe the public package before packing it: ' + name)
const hasEngine = names.includes('sheet') && (await readdir(join(root, 'packages/sheet'))).includes('engine')
const extra = { draw: ['fonts'], server: hasEngine ? ['migrations', 'engine'] : ['migrations'] }
const isTest = (file) => /(\.test|\.cases|-cases\.data)\.tsx?$/.test(file),
  exists = (path) =>
    access(path).then(
      () => true,
      () => false,
    )
const inside = async (folder) =>
  (await readdir(folder, { recursive: true, withFileTypes: true }))
    .filter((f) => f.isFile())
    .map((f) => join(f.parentPath, f.name))
    .sort()

async function declarations(config) {
  const folder = join(out, 'types')
  await run(
    process.execPath,
    ['node_modules/typescript/bin/tsc', '-p', config, '--outDir', folder, '--pretty', 'false'],
    { cwd: root, maxBuffer: 1e8 },
  ).catch((error) => {
    throw new Error(`The types have mistakes, so nothing is packed:\n${error.stdout}`)
  })
  return folder
}
async function look(file) {
  const text = await readFile(join(root, file), 'utf8'),
    parts = []
  for (const line of text.split('\n')) {
    const [, name, entry] = /^@import "@office\/(\w+)\/([\w.-]+)";$/.exec(line) ?? []
    if (name === undefined) {
      parts.push(line)
      continue
    }
    const { exports } = JSON.parse(await readFile(join(root, `packages/${name}/package.json`), 'utf8'))
    parts.push(await look(join(`packages/${name}`, exports[`./${entry}`])))
  }
  return parts.join('\n')
}
async function keepWhatIsReached(folder, entries) {
  const reached = new Set(),
    open = entries.map((entry) => join(folder, entry))
  for (let file = open.pop(); file !== undefined; file = open.pop()) {
    if (reached.has(file)) continue
    if (!(await exists(file))) throw new Error(`${relative(out, file)} is needed and is not in the package`)
    reached.add(file)
    if (!/\.(js|css|d\.ts)$/.test(file)) continue
    for (const [, , to] of (await readFile(file, 'utf8')).matchAll(
      /(?:\bfrom|\bimport|new URL\(|<reference path=|\burl\()\s*\(?\s*(['"])(\.{1,2}\/[^'"]+)\1/g,
    )) {
      const at = resolve(dirname(file), to)
      if (!to.endsWith('/'))
        open.push(
          file.endsWith('.d.ts')
            ? at.replace(/(?<!\.d)\.(js|css)$/, (end) => (end === '.js' ? '.d.ts' : '.css.d.ts'))
            : at,
        )
    }
  }
  for (const file of await inside(join(folder, 'dist'))) if (!reached.has(file)) await rm(file)
}
const vendored = new Map()
function pinOf(wants) {
  if (wants === 'workspace:*') return version
  const [, file, name, its] = /^file:..\/..\/(vendor\/([a-z-]+-(\d+\.\d+\.\d+))(?:-[0-9a-f]+)?\.tgz)$/.exec(wants) ?? []
  if (file === undefined) return wants
  vendored.set(`${name}.tgz`, file)
  return its
}
const inDist = (path) => path.replace(/^\.\/src\//, './dist/')
const entryOf = (path) =>
  path.endsWith('.css')
    ? { types: `${inDist(path)}.d.ts`, default: inDist(path) }
    : { types: inDist(path).replace(/\.tsx?$/, '.d.ts'), default: inDist(path).replace(/\.tsx?$/, '.js') }
function card(name, { exports, dependencies }) {
  const { react, ...others } = dependencies,
    isEngine = react !== undefined && name !== 'react'
  return {
    name: `@office/${name}`,
    version,
    description: about[name],
    private: true,
    license: 'Apache-2.0',
    type: 'module',
    engines: { bun: '1.5.0' },
    exports: {
      ...Object.fromEntries(Object.entries(exports).map(([entry, path]) => [entry, entryOf(path)])),
      './package.json': './package.json',
    },
    dependencies: Object.fromEntries(Object.entries(others).map(([dependency, wants]) => [dependency, pinOf(wants)])),
    ...(react === undefined ? {} : { peerDependencies: { react: '^19.2.0' } }),
    ...(isEngine ? { peerDependenciesMeta: { react: { optional: true } } } : {}),
  }
}
async function build(name, types) {
  const from = `packages/${name}`,
    to = join(out, 'packages', name)
  for (const file of await inside(join(root, from, 'src'))) {
    const path = relative(join(root, from, 'src'), file),
      target = join(to, 'dist', path)
    if (isTest(path) || path.endsWith('.d.ts') || path.endsWith('.md')) continue
    await mkdir(dirname(target), { recursive: true })
    if (path.endsWith('.css')) {
      await writeFile(target, await look(join(from, 'src', path)))
      await writeFile(`${target}.d.ts`, 'export {}\n')
      continue
    }
    if (path.endsWith('.json')) {
      await cp(file, target)
      continue
    }
    if (!/\.tsx?$/.test(path)) throw new Error(`Nobody has said how ${from}/src/${path} gets into the package`)
    await writeFile(target.replace(/\.tsx?$/, '.js'), await script(join(from, 'src', path)))
    await writeFile(
      target.replace(/\.tsx?$/, '.d.ts'),
      withJs(await readFile(join(types, from, 'src', path.replace(/\.tsx?$/, '.d.ts')), 'utf8')),
    )
  }
  if (name === 'draw') {
    await writeFile(join(to, 'dist/emscripten.d.ts'), 'interface EmscriptenModule {}\n')
    const face = join(to, 'dist/fonts/font-face.d.ts')
    await writeFile(face, `/// <reference path="../emscripten.d.ts" />\n${await readFile(face, 'utf8')}`)
  }
  if (name === 'pdf') {
    const engine = join(to, 'dist/pdfium/engine.d.ts'),
      said = await readFile(engine, 'utf8'),
      alone = said.replace(
        /^import type \{ WrappedPdfiumModule \} from '@embedpdf\/pdfium';?$/m,
        'type WrappedPdfiumModule = object',
      )
    if (alone === said) throw new Error('The types of @office/pdf no longer name PDFium as expected')
    await writeFile(engine, alone)
  }
  for (const folder of extra[name] ?? []) await cp(join(root, from, folder), join(to, folder), { recursive: true })
  if (name === 'server') {
    for (const part of ['index.html', 'in-chat.html', 'assets'])
      await cp(join(root, 'app/dist', part), join(to, 'app', part), { recursive: true })
  }
  await cp(join(root, 'LICENSE'), join(to, 'LICENSE'))
  await cp(join(root, from, 'README.md'), join(to, 'README.md'))
  await cp(join(out, 'THIRD-PARTY-LICENCES.txt'), join(to, 'THIRD-PARTY-LICENCES.txt'))
  const manifest = JSON.parse(await readFile(join(root, from, 'package.json'), 'utf8'))
  const its = card(name, manifest)
  const runtime = manifest.officeRuntime ?? []
  if (
    !Array.isArray(runtime) ||
    !runtime.every((file) => typeof file === 'string' && /^\.\/src\/deploy\/[a-z-]+\.ts$/.test(file))
  )
    throw Error('Expected private deploy entry points in ' + from + '/package.json')
  const entries = Object.values(its.exports).flatMap((entry) =>
    typeof entry === 'string' ? [entry] : [entry.types, entry.default],
  )
  for (const file of runtime) entries.push(entryOf(file).default)
  await writeFile(join(to, 'package.json'), `${JSON.stringify(its, undefined, 2)}\n`)
  await keepWhatIsReached(to, entries)
}

const config = await compilerConfig(root, names)
process.once('exit', () => {
  rmSync(dirname(config), { recursive: true, force: true })
})
await stopAtStrangers(root, config)
if (!(await exists(join(root, 'app/dist/in-chat.html'))))
  throw new Error('The app is not built yet. Run bun --bun run --filter @office/app build first')
for (const part of ['packages', 'types', 'archives']) await rm(join(out, part), { recursive: true, force: true })
await mkdir(join(out, 'archives'), { recursive: true })
await writeFile(join(out, 'THIRD-PARTY-LICENCES.txt'), await thirdParty(root))
if (hasEngine) await buildEngine(root)
const types = await declarations(config)
for (const name of names) await build(name, types)
for (const name of names) {
  const folder = join(out, 'packages', name)
  const entries = (await inside(folder)).map((path) => {
    const key = relative(folder, path).replaceAll('\\', '/')
    return ['package/' + key, { data: Bun.file(path), mode: 0o644 }]
  })
  await Bun.Archive.write(join(out, 'archives', `office-${name}-${version}.tgz`), Object.fromEntries(entries), {
    compress: 'gzip',
  })
}
for (const [name, file] of vendored) await cp(join(root, file), join(out, 'archives', name))
await rm(types, { recursive: true })
process.stdout.write(`Packed ${names.length} packages into ${relative(process.cwd(), join(out, 'archives'))}\n`)
