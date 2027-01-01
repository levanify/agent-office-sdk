import { readFile, stat } from 'node:fs/promises'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { builtPage } from './built-pages.ts'

const folder = await builtPage('chat'),
  again = await builtPage('chat')

it('C09 builds the chat page in a Bun-only workspace and reuses the complete asset set [cap:WORK-H4]', async () => {
  const html = await readFile(join(folder, 'chat.html'), 'utf8')
  expect(html).toContain('<title>Example chat</title>')
  const script = /src="(\/assets\/[\w.-]+\.js)"/.exec(html)?.[1]
  if (script === undefined) throw new Error('Missing compiled chat script')
  expect((await stat(join(folder, script))).size).toBeGreaterThan(0)
  expect(again).toBe(folder)
})
