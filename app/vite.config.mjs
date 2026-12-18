import { readdir, readFile } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import babel from '@rolldown/plugin-babel'
import react, { reactCompilerPreset } from '@vitejs/plugin-react'
import { defineConfig } from 'vite'

const fontFolder = fileURLToPath(new URL('../packages/draw/fonts/', import.meta.url))
/** @returns {import('vite').Plugin} */
const withFonts = () => ({
  name: 'fonts',
  async generateBundle() {
    for (const name of await readdir(fontFolder)) this.emitFile({ type: 'asset', fileName: `fonts/${name}`, source: await readFile(`${fontFolder}${name}`) })
  },
  configureServer(server) {
    server.middlewares.use('/fonts', (request, response, next) => {
      const name = decodeURIComponent((request.url ?? '').slice(1))
      readdir(fontFolder).then((names) => names.includes(name) ? readFile(`${fontFolder}${name}`) : undefined).then((bytes) => { if (bytes === undefined) next(); else response.end(bytes) }).catch(next)
    })
  },
})
const editors = /\/packages\/doc\//
const server = process.env['OFFICE_SERVER'] ?? 'http://localhost:4100'

const page = process.env['OFFICE_PAGE'] === 'chat' ? { input: fileURLToPath(new URL('./chat.html', import.meta.url)), folder: 'dist-chat' } : { input: fileURLToPath(new URL('./index.html', import.meta.url)), folder: 'dist' }

export default defineConfig(({ mode }) => ({
  root: fileURLToPath(new URL('.', import.meta.url)),
  plugins: [react(), babel({ exclude: [/node_modules/, editors], presets: [reactCompilerPreset({ panicThreshold: mode === 'check' ? 'all_errors' : 'none' })] }), withFonts()],
  build: { outDir: mode === 'check' ? 'dist-check' : page.folder, rolldownOptions: { input: page.input }, emptyOutDir: true, target: 'es2023', write: mode !== 'check', chunkSizeWarningLimit: 2_000 },
  server: { port: 5173, proxy: Object.fromEntries(['/v1', '/live', '/sign-in', '/sign-out', '/mcp'].map((path) => [path, { target: server, ws: path === '/live' }])) },
}))
