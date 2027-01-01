import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { gzipSync } from 'node:zlib'
import { expect, it } from 'vitest'
import { builtPage } from './built-pages.ts'

const folder = await builtPage('chat')

it('U09 keeps the production chat entry and module preloads below 110000 bytes with optional file types [cap:WORK-K2]', async () => {
  const html = await readFile(join(folder, 'chat.html'), 'utf8')
  const scripts = new Set<string>()
  for (const [tag, kind] of html.matchAll(/<(script|link)\b[^>]*>/g)) {
    if (kind === 'link' && !tag.includes('rel="modulepreload"')) continue
    const path = /\b(?:src|href)="([^"]*)"/.exec(tag)?.[1]
    if (path === undefined || !/^\/assets\/[\w.-]+\.js$/.test(path)) throw new Error('Missing local chat script')
    scripts.add(path)
  }
  expect(scripts.size).toBeGreaterThan(0)
  const sizes = await Promise.all([...scripts].map(async (path) => gzipSync(await readFile(join(folder, path))).length))
  expect(sizes.reduce((total, size) => total + size, 0)).toBeLessThan(110_000)
})
