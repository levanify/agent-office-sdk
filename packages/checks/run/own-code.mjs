import { createRequire } from 'node:module'
import { fileURLToPath, pathToFileURL } from 'node:url'
import { gzipSync } from 'node:zlib'

// node packages/checks/run/own-code.mjs [most bytes, 30000]
// How much of our own code a page loads that shows only a chat: what @office/react brings with it before a file opens, compressed, without React and the other packages from outside.
const root = fileURLToPath(new URL('../../../', import.meta.url)),
  need = createRequire(`${root}app/package.json`),
  from = (name) => import(pathToFileURL(need.resolve(name)).href)
const { build } = await from('vite'),
  { default: react, reactCompilerPreset } = await from('@vitejs/plugin-react'),
  { default: babel } = await from('@rolldown/plugin-babel'),
  most = Number(process.argv[2] ?? 30_000)
const used = ['OfficeProvider', 'OfficeWorkspace', 'ArtifactCard', 'useOffice', 'useOfficeNow'],
  entry = 'virtual:only-a-chat'
const made = await build({
  configFile: false,
  logLevel: 'error',
  root: `${root}app`,
  plugins: [
    {
      name: 'entry',
      resolveId: (id) => (id === entry ? `\0${entry}` : undefined),
      load: (id) =>
        id === `\0${entry}`
          ? `export { ${used.join(', ')} } from ${JSON.stringify(`${root}packages/react/src/public.ts`)}`
          : undefined,
    },
    react(),
    babel({ exclude: [/node_modules/], presets: [reactCompilerPreset({ panicThreshold: 'none' })] }),
  ],
  build: {
    write: false,
    target: 'es2023',
    modulePreload: false,
    rolldownOptions: {
      input: entry,
      preserveEntrySignatures: 'strict',
      external: (id) =>
        !id.startsWith('.') &&
        !id.startsWith('/') &&
        !id.startsWith('\0') &&
        !id.startsWith('virtual:') &&
        !id.startsWith('@office/'),
    },
  },
})
const output = (Array.isArray(made) ? made : [made]).flatMap((one) => one.output).filter((o) => o.type === 'chunk'),
  first = output.find((o) => o.isEntry),
  loaded = new Set()
const load = (name) => {
  const chunk = output.find((o) => o.fileName === name)
  if (chunk === undefined || loaded.has(chunk)) return
  loaded.add(chunk)
  chunk.imports.forEach(load)
}
load(first.fileName)
const size = [...loaded].reduce((sum, { code }) => sum + gzipSync(code).length, 0),
  parts = {}
for (const { modules } of loaded)
  for (const [id, { renderedLength }] of Object.entries(modules)) {
    const [, part = 'other'] =
      /packages\/(\w+\/src\/[\w-]+)/.exec(id) ??
      /node_modules\/(?:\.pnpm\/[^/]+\/node_modules\/)?((?:@[^/]+\/)?[^/]+)/.exec(id) ??
      []
    parts[part] = (parts[part] ?? 0) + renderedLength
  }
const later = new Set([...loaded].flatMap((chunk) => chunk.dynamicImports)),
  known = new Set(loaded)
for (const name of later) load(name)
const more = [...loaded].filter((chunk) => !known.has(chunk)).reduce((sum, { code }) => sum + gzipSync(code).length, 0)
console.log(
  Object.entries(parts)
    .sort(([, a], [, b]) => b - a)
    .slice(0, 20)
    .map(([part, n]) => `  ${String(Math.round(n / 1_000)).padStart(5)} KB before it is made smaller  ${part}`)
    .join('\n'),
)
console.log(
  `${(size / 1_000).toFixed(1)} KB of our code in ${known.size} pieces before the workspace is shown. The limit is ${(most / 1_000).toFixed(1)} KB. What can be loaded after it, with the workspace: ${(more / 1_000).toFixed(1)} KB, without a limit of its own`,
)
process.exitCode = size <= most && size > 1_000 ? 0 : 1
