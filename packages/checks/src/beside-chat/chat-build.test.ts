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

const config = new URL('../../../../app/vite.config.mjs', import.meta.url).href
const inConfig = async (code: string, mode: 'production' | 'development' = 'production'): Promise<string> =>
  (
    await promisify(execFile)(
      process.execPath,
      ['--no-env-file', '--no-install', '--eval', `import made, { circleIn } from ${JSON.stringify(config)}; ${code}`],
      { env: { ...process.env, NODE_ENV: mode } },
    )
  ).stdout.trim()

it('C09 finds the pieces of a page that need each other, and lets a piece serve many [cap:WORK-H4]', async () => {
  const circleIn = (needs: readonly (readonly [string, readonly string[]])[]): Promise<string> =>
    inConfig(`console.log(circleIn(new Map(${JSON.stringify(needs)}))?.join(' ') ?? 'none')`)
  const serves = [
    ['start', ['menu', 'grid']],
    ['menu', ['words']],
    ['grid', ['words']],
  ] as const
  expect(await circleIn([...serves, ['words', []]])).toBe('none')
  expect(await circleIn([...serves, ['words', ['grid']]])).toBe('words grid words')
})

it('C09 stops the build of a finished page at such a circle, and keeps a page under development in order [cap:WORK-H4]', async () => {
  const build = `const { plugins, build: { rolldownOptions: { output } } } = made({ mode: 'production' }),
    piece = (fileName, imports) => ({ type: 'chunk', fileName, imports }),
    stops = (...pieces) => {
      let isStopped = false
      for (const one of plugins.flat(9)) if (one.name === 'without-circles') one.generateBundle.call({ error: () => { isStopped = true } }, {}, pieces)
      return isStopped
    }
  console.log(stops(piece('a', ['b']), piece('b', ['a'])), stops(piece('a', ['b']), piece('b', [])), output.strictExecutionOrder)`
  expect(await inConfig(build)).toBe('true false false')
  expect(await inConfig(build, 'development')).toBe('false false true')
})
