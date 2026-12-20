import { execFile } from 'node:child_process'
import { dirname } from 'node:path'
import { fileURLToPath } from 'node:url'
import { promisify } from 'node:util'
import { expect, it } from 'vitest'
import { z } from 'zod'

it('V01 gives runnable Bun examples before requiring any installation inputs [cap:WORK-H4]', async () => {
  const root = fileURLToPath(new URL('../../../../', import.meta.url))
  const commands: string[] = []
  for (const path of ['app/src/server/start-example-chat.ts', 'packaging/licence.mjs', 'packaging/try.mjs', 'packaging/try-restore.mjs']) {
    const result = await promisify(execFile)(process.execPath, ['--no-env-file', '--no-install', path], {
      cwd: root, env: { PATH: dirname(process.execPath) }, timeout: 10_000,
    }).catch((error: unknown) => error)
    const { code, stdout, stderr } = z.object({ code: z.number(), stdout: z.string(), stderr: z.string() }).parse(result)
    const chat = path.startsWith('app/')
    expect(code).toBe(chat || path.endsWith('licence.mjs') ? 1 : 2)
    expect(chat ? stderr : stdout).toBe('')
    for (const line of (chat ? stdout : stderr).split('\n')) {
      if (!line.includes(path)) continue
      const example = line.trim().replace(/^Say where the signing key is: /, '')
      const end = example.indexOf(path) + path.length
      const mode = path.endsWith('licence.mjs') ? ' ' + example.slice(end).trim().split(' ', 1).join('') : ''
      commands.push(example.slice(0, end) + mode)
    }
  }
  expect(commands).toEqual([
    'bun --no-env-file --no-install app/src/server/start-example-chat.ts',
    'bun --no-env-file --no-install packaging/licence.mjs pair',
    'bun --no-env-file --no-install packaging/licence.mjs sign',
    'bun --no-env-file --no-install packaging/try.mjs',
    'bun --no-env-file --no-install packaging/try-restore.mjs',
  ])
})
