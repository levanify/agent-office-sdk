import { execFile } from 'node:child_process'
import { readFile, stat } from 'node:fs/promises'
import { join } from 'node:path'
import { promisify } from 'node:util'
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

it('C09 finds the pieces of a page that need each other, and lets a piece serve many [cap:WORK-H4]', async () => {
  const config = new URL('../../../../app/vite.config.mjs', import.meta.url).href
  const circleIn = async (needs: readonly (readonly [string, readonly string[]])[]): Promise<string> =>
    (
      await promisify(execFile)(process.execPath, [
        '--no-env-file',
        '--no-install',
        '--eval',
        `import { circleIn } from ${JSON.stringify(config)}; console.log(circleIn(new Map(${JSON.stringify(needs)}))?.join(' ') ?? 'none')`,
      ])
    ).stdout.trim()
  const serves = [
    ['start', ['menu', 'grid']],
    ['menu', ['words']],
    ['grid', ['words']],
  ] as const
  expect(await circleIn([...serves, ['words', []]])).toBe('none')
  expect(await circleIn([...serves, ['words', ['grid']]])).toBe('words grid words')
})
