import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { createServer } from 'node:http'
import { createRequire } from 'node:module'
import { tmpdir } from 'node:os'
import { basename, join } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'
import { chromium } from 'playwright-core'

const root = fileURLToPath(new URL('../../../', import.meta.url)),
  need = createRequire(`${root}app/package.json`),
  from = (name) => import(pathToFileURL(need.resolve(name)).href)
const { build } = await from('vite'),
  { default: react, reactCompilerPreset } = await from('@vitejs/plugin-react'),
  { default: babel } = await from('@rolldown/plugin-babel')
const kinds = { html: 'text/html', js: 'text/javascript', css: 'text/css', wasm: 'application/wasm' }
const aliasesIn = (root) => [
  ...['react/jsx-runtime', 'react/compiler-runtime', 'react-dom/client', 'react-dom', 'react'].map((name) => ({
    find: new RegExp(`^${name}$`),
    replacement: need.resolve(name),
  })),
  { find: /^@office\/draw\/look\.css$/, replacement: `${root}packages/draw/src/editor/look.css` },
  { find: /^@office\/(\w+)\/editor\.css$/, replacement: `${root}packages/$1/src/editor/editor.css` },
  { find: /^@office\/(\w+)\/editor$/, replacement: `${root}packages/$1/src/editor/public.ts` },
  { find: /^@office\/(\w+)$/, replacement: `${root}packages/$1/src/public.ts` },
]
const planted = ({ file, from: right, to: wrong, end = '' }) => {
  let found = false
  return {
    name: 'planted',
    enforce: 'pre',
    transform(code, id) {
      if (!id.endsWith(file.includes('/') ? `/${file}` : `/editor/${file}`)) return null
      if (!code.includes(right)) throw new Error(`Nothing to change in ${file}: ${right}`)
      found = true
      return { code: `${code.replace(right, wrong)}\n${end}`, map: null }
    },
    buildEnd(error) {
      if (error === undefined && !found) throw new Error(`The page has no file ${file}, so no mistake was planted`)
    },
  }
}
process.env.NODE_ENV = 'production'
export async function servePage(mistake, type = 'sheet', { readable = false, at: place = root } = {}) {
  const folder = await mkdtemp(join(tmpdir(), 'sheet-editor-')),
    out = join(folder, 'out')
  await writeFile(
    join(folder, 'index.html'),
    `<!doctype html><html lang="en"><meta charset="utf-8"><link rel="icon" href="data:,"><title>Sheet</title><style>html,body,#root{height:100%;margin:0}</style><div id="root"></div><script type="module" src="./begin.js"></script></html>`,
  )
  await writeFile(
    join(folder, 'begin.js'),
    `import '@office/draw/look.css'\nimport '@office/${type}/editor.css'\nimport ${JSON.stringify(`${place}packages/checks/src/${type}-editor/page.tsx`)}\n`,
  )
  await build({
    root: folder,
    configFile: false,
    logLevel: 'error',
    define: { 'process.env.NODE_ENV': '"production"' },
    resolve: { dedupe: ['react', 'react-dom'], alias: aliasesIn(place) },
    plugins: [
      ...(mistake === undefined ? [] : [planted(mistake)]),
      react(),
      babel({ presets: [reactCompilerPreset({ panicThreshold: 'all_errors' })] }),
    ],
    build: { outDir: out, target: 'esnext', minify: !readable, chunkSizeWarningLimit: 9_000 },
  })
  const server = createServer((request, response) => {
    const path = decodeURIComponent(new URL(request.url, 'http://page').pathname),
      file = path.startsWith('/fonts/')
        ? join(root, 'packages/draw/fonts', basename(path))
        : path.startsWith('/file/')
          ? join(root, 'test-files', path.slice(6))
          : path.startsWith('/reference/')
            ? join(root, path)
            : join(out, path === '/' ? 'index.html' : path)
    if (file.includes('..')) {
      response.writeHead(400).end()
      return
    }
    readFile(file).then(
      (bytes) => {
        response
          .writeHead(200, { 'content-type': kinds[file.split('.').pop()] ?? 'application/octet-stream' })
          .end(bytes)
      },
      () => {
        response.writeHead(404).end()
      },
    )
  })
  await new Promise((done) => {
    server.listen(0, '127.0.0.1', done)
  })
  let launching
  const browserForPages = () =>
    (launching ??= chromium
      .launch({ channel: 'chrome', headless: true, args: ['--enable-precise-memory-info', '--js-flags=--expose-gc'] })
      .catch((error) => {
        launching = undefined
        throw error
      }))
  return {
    address: `http://127.0.0.1:${server.address().port}/`,
    async open(what, { width = 1280, height = 760, sharp = 2, locale = 'en-GB' } = {}) {
      const browser = await browserForPages()
      const context = await browser.newContext({
          viewport: { width, height },
          deviceScaleFactor: sharp,
          locale,
          permissions: ['clipboard-read', 'clipboard-write'],
        }),
        page = await context.newPage(),
        errors = []
      page.on('pageerror', (error) => {
        errors.push(error.message)
      })
      page.on('requestfailed', (request) => {
        errors.push(`${request.url()} ${request.failure()?.errorText}`)
      })
      page.on('console', (message) => {
        if (message.type() === 'error') errors.push(message.text())
      })
      await page.goto(`http://127.0.0.1:${server.address().port}/`)
      await page
        .waitForFunction(() => globalThis.ready === true, undefined, { timeout: 50_000 })
        .catch((error) => {
          throw new Error(`The page did not begin. It said: ${errors.slice(0, 5).join(' | ') || 'nothing'}`, {
            cause: error,
          })
        })
      if (what !== undefined) {
        await page.evaluate((name) => globalThis.openFixture(name), what)
        await page.waitForTimeout(400)
      }
      return { page, errors, close: () => context.close() }
    },
    async close() {
      try {
        if (launching !== undefined) await (await launching).close()
      } finally {
        await new Promise((done) => server.close(done))
        await rm(folder, { recursive: true, force: true })
      }
    },
  }
}
