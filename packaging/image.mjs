import { execFile, spawn } from 'node:child_process'
import { once } from 'node:events'
import { access, cp, mkdir, readFile, rm, writeFile } from 'node:fs/promises'
import { createPublicKey } from 'node:crypto'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { isDeepStrictEqual, parseArgs, promisify } from 'node:util'
import { localTag, version } from './image-tag.mjs'
import { script } from './compile.mjs'

const run = promisify(execFile),
  out = fileURLToPath(new URL('./dist/', import.meta.url)),
  from = fileURLToPath(new URL('./container/', import.meta.url)),
  stage = join(out, 'image')
const { values } = parseArgs({
  options: {
    tag: { type: 'string' },
    platform: { type: 'string', default: `linux/${process.arch === 'x64' ? 'amd64' : process.arch}` },
    'licence-key': { type: 'string' },
    offline: { type: 'boolean', default: false },
    'without-pictures': { type: 'boolean', default: false },
  },
})
const cpu = { 'linux/arm64': 'arm64', 'linux/amd64': 'x64' }[values.platform],
  tag = localTag(values.tag),
  image = `office-server:${tag}`,
  tools = `office-tools:${tag}`
if (cpu === undefined) throw new Error(`There is no image for ${values.platform}. Choose linux/arm64 or linux/amd64`)
const aloud = async (command, args, cwd) => {
  const [code] = await once(spawn(command, args, { cwd, stdio: 'inherit' }), 'close')
  if (code !== 0) throw new Error(`${command} ${args[0]} did not succeed`)
}

await rm(stage, { recursive: true, force: true })
await mkdir(join(stage, 'server'), { recursive: true })
await mkdir(join(stage, 'archives'))
await cp(join(out, 'THIRD-PARTY-LICENCES.txt'), join(stage, 'THIRD-PARTY-LICENCES.txt'))
for (const name of ['serve', 'settings', 'trial', 'run', 'move', 'place-here', 'backup', 'restore'])
  await writeFile(join(stage, 'server', `${name}.js`), await script(`app/src/server/${name}.ts`))
await cp(join(from, '../compile-server.mjs'), join(stage, 'compile-server.mjs'))
await cp(join(from, 'make-secrets.mjs'), join(stage, 'server/make-secrets.js'))
if (values['licence-key'] !== undefined) {
  const open = createPublicKey(await readFile(values['licence-key'], 'utf8')).export({ type: 'spki', format: 'pem' })
  await writeFile(join(stage, 'server/licence-key.pem'), open)
}
const filename = (name) => `office-${name}-${version}.tgz`
const archive = (name) => 'file:archives/' + filename(name)
const pending = new Set(['server'])
const overrides = {}
let zod
for (const name of pending) {
  const id = '@office/' + name
  const file = filename(name)
  const copy = join(stage, 'archives', file)
  await cp(join(out, 'archives', file), copy)
  const manifest = JSON.parse(await readFile(join(out, 'packages', name, 'package.json'), 'utf8'))
  const entries = await new Bun.Archive(Bun.file(copy)).files('package/package.json')
  const packed = entries.get('package/package.json')
  if (
    manifest.name !== id ||
    manifest.version !== version ||
    !packed ||
    !isDeepStrictEqual(manifest, JSON.parse(await packed.text()))
  )
    throw new Error('Expected ' + id + '@' + version + ' in ' + file)
  if (name === 'server') zod = manifest.dependencies.zod
  else overrides[id] = archive(name)
  for (const [dependency, pin] of Object.entries(manifest.dependencies)) {
    if (!dependency.startsWith('@office/')) continue
    if (!/^@office\/[a-z][a-z0-9-]*$/.test(dependency) || pin !== version)
      throw new Error('Expected ' + dependency + '@' + version + ' in ' + id)
    pending.add(dependency.slice('@office/'.length))
  }
}
await writeFile(
  join(stage, 'package.json'),
  JSON.stringify(
    {
      name: 'office-server',
      version,
      private: true,
      type: 'module',
      engines: { bun: '1.5.0' },
      dependencies: { '@office/server': archive('server'), zod },
      overrides,
    },
    undefined,
    2,
  ),
)
await aloud(
  process.execPath,
  [
    '--no-env-file',
    'install',
    '--production',
    '--omit=peer',
    '--linker=hoisted',
    '--os=linux',
    '--cpu=' + cpu,
    '--libc=glibc',
    '--ignore-scripts',
    ...(values.offline ? ['--offline'] : []),
  ],
  stage,
)
const hasPictures = await access(join(stage, `node_modules/@napi-rs/canvas-linux-${cpu}-gnu`)).then(
  () => true,
  () => false,
)
if (!hasPictures && !values['without-pictures'])
  throw new Error(
    `@napi-rs/canvas-linux-${cpu}-gnu is not on this computer, and without it the server cannot draw pictures. Leave out --offline to download it, or add --without-pictures`,
  )
await aloud('docker', [
  'build',
  '--platform',
  values.platform,
  '--network',
  'none',
  '--pull=false',
  '--provenance=false',
  '--tag',
  image,
  '--file',
  join(from, 'Dockerfile'),
  stage,
])
await aloud('docker', [
  'build',
  '--platform',
  values.platform,
  '--network',
  'none',
  '--pull=false',
  '--provenance=false',
  '--tag',
  tools,
  '--build-arg',
  `SERVER=${image}`,
  '--file',
  join(from, 'Dockerfile.tools'),
  from,
])

const { stdout } = await run(
    'docker',
    [
      'run',
      '--rm',
      '--network',
      'none',
      '--platform',
      values.platform,
      image,
      'find',
      '/app',
      '/data',
      '/record',
      '/secrets',
      '-type',
      'f',
    ],
    { maxBuffer: 1e8 },
  ),
  files = stdout.trim().split('\n')
const mayBe = [
    /^\/app\/(package\.json|THIRD-PARTY-LICENCES\.txt|office-server)$/,
    /^\/app\/server\/(settings|trial|run|move|place-here|backup|restore|make-secrets)\.js$/,
    /^\/app\/server\/licence-key\.pem$/,
    /^\/app\/node_modules\//,
  ],
  ours = /^\/app\/node_modules\/@office\//
const mayNot = [
    /\.env(\.|$)/,
    /\/\.local\//,
    /test-files|\/reference\/|\/experiments?\//,
    /PRIVATE KEY/,
    /\.xlsx$|\.pptx$|\.docx$/,
  ],
  notOfOurs = [/\.test\.|-cases\.data\.|\/checks\//, /\.tsx?$(?<!\.d\.ts)/]
const wrong = files.filter(
  (file) =>
    !mayBe.some((p) => p.test(file)) ||
    mayNot.some((p) => p.test(file)) ||
    (ours.test(file) && notOfOurs.some((p) => p.test(file))),
)
if (!files.includes('/app/office-server')) throw new Error('Missing compiled office-server')
if (wrong.length > 0) throw new Error(`These files do not belong in the image:\n${wrong.slice(0, 20).join('\n')}`)
process.stdout.write(
  `${image} for ${values.platform} has ${files.length} files of ours and of our libraries, and nothing that does not belong there${hasPictures ? '' : '. IT CANNOT DRAW PICTURES. Use it for tries only'}\n`,
)
