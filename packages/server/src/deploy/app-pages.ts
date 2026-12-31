import { Effect } from 'effect'
import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { serveStatic } from 'hono/serve-static'
import type { Hono } from 'hono'

const pages: readonly string[] = [
  '/',
  '/files/:id',
  '/folders/:id',
  '/review/:id',
  '/approve/:id',
  '/search',
  '/shared',
  '/bin',
  '/settings',
]
const rules =
  "default-src 'self'; script-src 'self' 'wasm-unsafe-eval'; style-src 'self' 'unsafe-inline'; media-src blob:; img-src 'self' data: blob:; font-src 'self' data: blob:; connect-src 'self'; worker-src 'self' blob:; frame-src blob:; object-src 'none'; base-uri 'none'; form-action 'self'; frame-ancestors 'self'"

export const appPages =
  (folder: string) =>
  (app: Hono): void => {
    const first = () =>
      Effect.gen(function* () {
        return yield* Effect.promise(() => readFile(join(folder, 'index.html'), 'utf8'))
      })
    for (const path of pages)
      app.get(path, (c) =>
        Effect.gen(function* () {
          return c.html(yield* first(), 200, { 'content-security-policy': rules, 'cache-control': 'no-cache' })
        }),
      )
    app.get('/assets/*', filesIn(folder, 'public, max-age=31536000, immutable'))
  }
export const fontPages =
  (fontFolder: URL) =>
  (app: Hono): void => {
    app.get('/fonts/*', filesIn(fileURLToPath(new URL('..', fontFolder)), 'public, max-age=86400'))
  }

function interval(range: string, size: number): { readonly first: number; readonly end: number } | undefined {
  const parts = /^bytes=(\d*)-(\d*)$/.exec(range)
  if (parts === null || (parts[1] === '' && parts[2] === '')) return undefined
  const first = parts[1] === '' ? Math.max(0, size - Number(parts[2])) : Number(parts[1])
  const end = parts[1] === '' || parts[2] === '' ? size : Math.min(size, Number(parts[2]) + 1)
  return first < end ? { first, end } : undefined
}

const filesIn = (root: string, caching: string) =>
  serveStatic({
    root,
    join,
    getContent(path, c) {
      return Effect.gen(function* () {
        const file = Bun.file(path)
        if (!(yield* Effect.promise(() => file.exists()))) return null
        const modified = new Date(file.lastModified).toUTCString(),
          size = file.size
        const headers = new Headers({
          'cache-control': caching,
          'accept-ranges': 'bytes',
          'last-modified': modified,
          'content-type': file.type === '' ? 'application/octet-stream' : file.type,
          'content-length': String(size),
        })
        if (c.req.method === 'HEAD') return new Response(null, { headers })
        const range = c.req.header('range'),
          validator = c.req.header('if-range')
        if (range === undefined || (validator !== undefined && validator !== modified))
          return new Response(file, { headers })
        const part = interval(range, size)
        if (part === undefined) {
          headers.set('content-range', 'bytes */' + String(size))
          headers.set('content-length', '0')
          return new Response(null, { headers, status: 416 })
        }
        headers.set('content-length', String(part.end - part.first))
        headers.set('content-range', `bytes ${part.first}-${part.end - 1}/${size}`)
        return new Response(file.slice(part.first, part.end), { headers, status: 206 })
      })
    },
  })
