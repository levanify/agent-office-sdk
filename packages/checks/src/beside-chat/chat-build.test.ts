import { readFile, stat } from 'node:fs/promises'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { builtPage } from './built-pages.ts'

it('C09 builds the chat page in a Bun-only workspace and reuses the complete asset set [cap:WORK-H4]', async () => {
  const [result] = await Promise.allSettled([builtPage('chat')])
  expect(result.status).toBe('fulfilled')
  if (result.status === 'rejected') throw result.reason
  const html = await readFile(join(result.value, 'chat.html'), 'utf8')
  expect(html).toContain('<title>Example chat</title>')
  const script = /src="(\/assets\/[\w.-]+\.js)"/.exec(html)?.[1]
  if (script === undefined) throw new Error('Missing compiled chat script')
  expect((await stat(join(result.value, script))).size).toBeGreaterThan(0)
  expect(await builtPage('chat')).toBe(result.value)
}, 240_000)
