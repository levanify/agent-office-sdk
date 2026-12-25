import { readdir, readFile } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import babel from '@rolldown/plugin-babel'
import react, { reactCompilerPreset } from '@vitejs/plugin-react'
import { build, defineConfig } from 'vite'

const fontFolder = fileURLToPath(new URL('../packages/draw/fonts/', import.meta.url))
/** @returns {import('vite').Plugin} */
const withFonts = () => ({
  name: 'fonts',
  async generateBundle() {
    for (const name of await readdir(fontFolder))
      this.emitFile({ type: 'asset', fileName: `fonts/${name}`, source: await readFile(`${fontFolder}${name}`) })
  },
  configureServer(server) {
    server.middlewares.use('/fonts', (request, response, next) => {
      const name = decodeURIComponent((request.url ?? '').slice(1))
      readdir(fontFolder)
        .then((names) => (names.includes(name) ? readFile(`${fontFolder}${name}`) : undefined))
        .then((bytes) => {
          if (bytes === undefined) next()
          else response.end(bytes)
        })
        .catch(next)
    })
  },
})
/** @param {boolean} strict */
const compiled = (strict) => [
  react(),
  babel({
    exclude: [/node_modules/],
    presets: [reactCompilerPreset({ panicThreshold: strict ? 'all_errors' : 'none' })],
  }),
]
/** @param {string} path */
const here = (path) => fileURLToPath(new URL(path, import.meta.url)),
  target = 'es2023'
/** @param {string} text @param {string} tag */
const inOnePiece = (text, tag) => text.replaceAll(`</${tag}`, `<\\/${tag}`).replaceAll('<!--', '<\\!--')
/** @param {boolean} strict @returns {import('vite').Plugin} */
const withInChat = (strict) => ({
  name: 'in-chat',
  apply: 'build',
  async generateBundle() {
    const made = await build({
      configFile: false,
      logLevel: 'error',
      root: here('.'),
      plugins: compiled(strict),
      build: {
        write: false,
        target,
        modulePreload: false,
        cssCodeSplit: false,
        assetsInlineLimit: () => true,
        rolldownOptions: { input: here('./in-chat.html'), output: { codeSplitting: false } },
      },
    })
    const output = (Array.isArray(made) ? made : 'output' in made ? [made] : []).flatMap((one) => one.output),
      script = output.flatMap((o) => (o.type === 'chunk' ? [o.code] : [])),
      style = output.flatMap((o) => (o.type === 'asset' && o.fileName.endsWith('.css') ? [String(o.source)] : [])),
      page = output
        .flatMap((o) => (o.type === 'asset' && o.fileName === 'in-chat.html' ? [String(o.source)] : []))
        .at(0)
    const only = script.at(0)
    if (only === undefined || script.length > 1 || page === undefined || output.length !== 2 + style.length)
      throw new Error(
        `The view inside a chat has to be one piece, but it became ${output.map((o) => o.fileName).join(', ')}`,
      )
    const bare = page.replace(/\s*<(script|link)[^>]*(src|href)="[^"]*"[^>]*>(<\/script>)?/g, '')
    this.emitFile({
      type: 'asset',
      fileName: 'in-chat.html',
      source: bare
        .replace('</head>', () => `<style>${style.map((s) => inOnePiece(s, 'style')).join('')}</style></head>`)
        .replace('</body>', () => `<script type="module">${inOnePiece(only, 'script')}</script></body>`),
    })
  },
})
const server = process.env['OFFICE_SERVER'] ?? 'http://localhost:4100'

const page =
  process.env['OFFICE_PAGE'] === 'chat'
    ? { input: here('./chat.html'), folder: 'dist-chat', more: [] }
    : { input: here('./index.html'), folder: 'dist', more: [withInChat] }

export default defineConfig(({ mode }) => ({
  root: fileURLToPath(new URL('.', import.meta.url)),
  plugins: [...compiled(mode === 'check'), withFonts(), ...page.more.map((make) => make(mode === 'check'))],
  build: {
    outDir: mode === 'check' ? 'dist-check' : page.folder,
    rolldownOptions: {
      input: page.input,
      output: {
        codeSplitting: {
          includeDependenciesRecursively: false,
          groups: [
            { name: 'start', priority: 1, tags: ['$initial'] },
            { name: 'shared', minShareCount: 2, entriesAware: true, entriesAwareMergeThreshold: 6_000 },
          ],
        },
      },
    },
    emptyOutDir: true,
    target,
    write: mode !== 'check',
    chunkSizeWarningLimit: 2_000,
  },
  server: {
    port: 5173,
    proxy: Object.fromEntries(
      ['/v1', '/live', '/access', '/.well-known', '/organisation', '/mcp'].map((path) => [
        path,
        { target: server, ws: path === '/live' },
      ]),
    ),
  },
}))
