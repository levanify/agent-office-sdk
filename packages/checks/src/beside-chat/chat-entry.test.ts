import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { gzipSync } from 'node:zlib'
import { expect, it } from 'vitest'
import { builtPage } from './built-pages.ts'

it('U09 keeps the production chat entry and module preloads below 110000 bytes with optional file types [cap:WORK-K2] [cap:RT-01]', async () => {
  const folder = await builtPage('chat')
  const html = await readFile(join(folder, 'chat.html'), 'utf8')
  const scripts = new Set<string>()
  const collect = (attribute: string) => ({
    element(element: { readonly getAttribute: (name: string) => string | null }) {
      const path = element.getAttribute(attribute)
      if (path === null || !/^\/assets\/[\w.-]+\.js$/.test(path)) throw new Error('Missing local chat script')
      scripts.add(path)
    },
  })
  await new HTMLRewriter()
    .on('script[src]', collect('src'))
    .on('link[rel="modulepreload"]', collect('href'))
    .transform(new Response(html))
    .text()
  expect(scripts.size).toBeGreaterThan(0)
  const sizes = await Promise.all([...scripts].map(async (path) => gzipSync(await readFile(join(folder, path))).length))
  expect(sizes.reduce((total, size) => total + size, 0)).toBeLessThan(110_000)
})
