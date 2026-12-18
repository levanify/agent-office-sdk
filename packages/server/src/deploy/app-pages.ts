import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { serveStatic } from '@hono/node-server/serve-static'
import type { Hono } from 'hono'

const pages: readonly string[] = ['/', '/files/:id', '/folders/:id', '/review/:id', '/approve/:id', '/search', '/shared', '/bin', '/settings']
const rules = "default-src 'self'; script-src 'self' 'wasm-unsafe-eval'; style-src 'self' 'unsafe-inline'; img-src 'self' data: blob:; font-src 'self' data: blob:; connect-src 'self'; worker-src 'self' blob:; frame-src blob:; object-src 'none'; base-uri 'none'; form-action 'self'; frame-ancestors 'self'"

export const appPages = (folder: string) => (app: Hono): void => {
  const first = async (): Promise<string> => readFile(join(folder, 'index.html'), 'utf8')
  for (const path of pages) app.get(path, async (c) => c.html(await first(), 200, { 'content-security-policy': rules, 'cache-control': 'no-cache' }))
  app.get('/assets/*', serveStatic({ root: folder, onFound: (_path, c) => { c.header('cache-control', 'public, max-age=31536000, immutable') } }))
}
export const fontPages = (fontFolder: URL) => (app: Hono): void => {
  app.get('/fonts/*', serveStatic({ root: fileURLToPath(new URL('..', fontFolder)), onFound: (_path, c) => { c.header('cache-control', 'public, max-age=86400') } }))
}
