import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { DateTime, Effect } from 'effect'
import { get, nothingHere, type Ask, type Page } from '../http/route.ts'
import { asItCame, onDisk } from '../store/db/trouble.ts'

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
const filesIn = (root: string, caching: string) =>
  Effect.fn('filesIn')(function* (ask: Ask) {
    const name = ask.params['*'] ?? ''
    if (name === '' || leavesTheFolder.test(name)) return nothingHere()
    const file = Bun.file(join(root, name))
    if (!(yield* asItCame(onDisk(() => file.exists())))) return nothingHere()
    const modified = DateTime.toDateUtc(DateTime.makeUnsafe(file.lastModified)).toUTCString(),
      size = file.size
    const headers = new Headers({
      'cache-control': caching,
      'accept-ranges': 'bytes',
      'last-modified': modified,
      'content-type': file.type === '' ? 'application/octet-stream' : file.type,
      'content-length': String(size),
    })
    const range = ask.header('range'),
      validator = ask.header('if-range')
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
