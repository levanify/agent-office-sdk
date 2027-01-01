import { createReadStream, type Stats } from 'node:fs'
import { readFile, stat } from 'node:fs/promises'
import { extname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { DateTime, Effect } from 'effect'
import { get, nothingHere, type Ask, type Page } from '../http/route.ts'
import { asItCame, onDisk } from '../store/db/trouble.ts'
import { streamOf } from './web-streams.ts'

const pages: readonly Page['path'][] = [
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
const headers = {
  'content-type': 'text/html; charset=UTF-8',
  'content-security-policy': rules,
  'cache-control': 'no-cache',
} as const

export const appPages = (folder: string): readonly Page[] => {
  const first = asItCame(onDisk(() => readFile(join(folder, 'index.html'), 'utf8')))
  return [
    ...pages.map((path) => get(path, () => Effect.map(first, (html) => new Response(html, { headers })))),
    get('/assets/*', filesIn(join(folder, 'assets'), 'public, max-age=31536000, immutable')),
  ]
}
export const fontPages = (fontFolder: URL): readonly Page[] => [
  get('/fonts/*', filesIn(fileURLToPath(fontFolder), 'public, max-age=86400')),
]

function interval(range: string, size: number): { readonly first: number; readonly end: number } | undefined {
  const parts = /^bytes=(\d*)-(\d*)$/.exec(range)
  if (parts === null || (parts[1] === '' && parts[2] === '')) return undefined
  const first = parts[1] === '' ? Math.max(0, size - Number(parts[2])) : Number(parts[1])
  const end = parts[1] === '' || parts[2] === '' ? size : Math.min(size, Number(parts[2]) + 1)
  return first < end ? { first, end } : undefined
}

const leavesTheFolder = /(?:^|[/\\])\.{1,2}(?:$|[/\\])|[/\\]{2,}|^[/\\]|\0/
const kinds: ReadonlyMap<string, string> = new Map([
  ['.css', 'text/css;charset=utf-8'],
  ['.gif', 'image/gif'],
  ['.html', 'text/html;charset=utf-8'],
  ['.ico', 'image/x-icon'],
  ['.jpg', 'image/jpeg'],
  ['.js', 'text/javascript;charset=utf-8'],
  ['.json', 'application/json;charset=utf-8'],
  ['.map', 'application/json;charset=utf-8'],
  ['.mjs', 'text/javascript;charset=utf-8'],
  ['.otf', 'font/otf'],
  ['.pdf', 'application/pdf'],
  ['.png', 'image/png'],
  ['.svg', 'image/svg+xml'],
  ['.ttf', 'font/ttf'],
  ['.txt', 'text/plain;charset=utf-8'],
  ['.wasm', 'application/wasm'],
  ['.webp', 'image/webp'],
  ['.woff', 'font/woff'],
  ['.woff2', 'font/woff2'],
])
const fileAt = (path: string): Effect.Effect<Stats | undefined> =>
  onDisk(() => stat(path)).pipe(
    Effect.map((found) => (found.isFile() ? found : undefined)),
    Effect.catchTag('DiskRefused', (refused) =>
      ['ENOENT', 'ENOTDIR', 'ENAMETOOLONG'].includes(refused.code) ? Effect.succeed(undefined) : Effect.fail(refused),
    ),
    asItCame,
  )
const partOf = (path: string, first: number, end: number): ReadableStream<Uint8Array<ArrayBuffer>> | null => {
  if (first >= end) return null
  const file = createReadStream(path, { start: first, end: end - 1 })
  return streamOf(file, {
    left: () => {
      file.destroy()
    },
  })
}
const filesIn = (root: string, caching: string) =>
  Effect.fn('filesIn')(function* (ask: Ask) {
    const name = ask.params['*'] ?? ''
    if (name === '' || leavesTheFolder.test(name)) return nothingHere()
    const path = join(root, name),
      file = yield* fileAt(path)
    if (file === undefined) return nothingHere()
    const modified = DateTime.toDateUtc(DateTime.makeUnsafe(file.mtimeMs)).toUTCString(),
      size = file.size
    const headers = new Headers({
      'cache-control': caching,
      'accept-ranges': 'bytes',
      'last-modified': modified,
      'content-type': kinds.get(extname(name).toLowerCase()) ?? 'application/octet-stream',
      'content-length': String(size),
    })
    const range = ask.header('range'),
      validator = ask.header('if-range')
    if (range === undefined || (validator !== undefined && validator !== modified))
      return new Response(partOf(path, 0, size), { headers })
    const part = interval(range, size)
    if (part === undefined) {
      headers.set('content-range', 'bytes */' + String(size))
      headers.set('content-length', '0')
      return new Response(null, { headers, status: 416 })
    }
    headers.set('content-length', String(part.end - part.first))
    headers.set('content-range', `bytes ${part.first}-${part.end - 1}/${size}`)
    return new Response(partOf(path, part.first, part.end), { headers, status: 206 })
  })
