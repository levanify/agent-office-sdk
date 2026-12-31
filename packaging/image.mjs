import { execFile, spawn } from 'node:child_process'
import { once } from 'node:events'
import { access, cp, mkdir, readFile, rm, writeFile } from 'node:fs/promises'
import { createPublicKey } from 'node:crypto'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { parseArgs, promisify } from 'node:util'
import { serverArchives } from './image-archives.ts'
import { localTag, version } from './image-tag.mjs'
import { programs } from './programs.mjs'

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
await cp(join(out, 'THIRD-PARTY-LICENCES.txt'), join(stage, 'THIRD-PARTY-LICENCES.txt'))
const made = await programs(['serve', 'move', 'place-here', 'backup', 'restore'])
for (const [name, text] of made) await writeFile(join(stage, 'server', `${name}.js`), text)
await cp(join(from, '../compile-server.mjs'), join(stage, 'compile-server.mjs'))
await cp(join(from, 'make-secrets.mjs'), join(stage, 'server/make-secrets.js'))
if (values['licence-key'] !== undefined) {
  const open = createPublicKey(await readFile(values['licence-key'], 'utf8')).export({ type: 'spki', format: 'pem' })
  await writeFile(join(stage, 'server/licence-key.pem'), open)
}
const { dependencies, overrides } = await serverArchives(out, stage, version)
await writeFile(
  join(stage, 'package.json'),
  JSON.stringify(
    {
      name: 'office-server',
      version,
      private: true,
      type: 'module',
      engines: { bun: '1.5.0' },
      dependencies,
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
const programsThere = ['make-secrets', ...made.keys()]
  .filter((name) => name !== 'serve')
  .map((name) => `/app/server/${name}.js`)
const wrong = files.filter(
  (file) =>
    !(programsThere.includes(file) || mayBe.some((p) => p.test(file))) ||
    mayNot.some((p) => p.test(file)) ||
    (ours.test(file) && notOfOurs.some((p) => p.test(file))),
)
for (const file of ['/app/office-server', ...programsThere])
  if (!files.includes(file)) throw new Error(`${file} is missing in the image`)
if (wrong.length > 0) throw new Error(`These files do not belong in the image:\n${wrong.slice(0, 20).join('\n')}`)
process.stdout.write(
  `${image} for ${values.platform} has ${files.length} files of ours and of our libraries, and nothing that does not belong there${hasPictures ? '' : '. IT CANNOT DRAW PICTURES. Use it for tries only'}\n`,
)
