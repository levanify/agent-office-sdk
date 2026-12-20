import { readFile } from 'node:fs/promises'
import { dirname, join } from 'node:path'
import { expect, it } from 'vitest'
import { run } from '../../factory/closed/programs.ts'
import { ourRepository } from './small-repository.ts'

it('M07 runs the workspace test command with just the pinned Bun executable and its isolated libraries', async () => {
  const manifest: unknown = JSON.parse(await readFile(join(ourRepository, 'package.json'), 'utf8'))
  expect(manifest).toMatchObject({ packageManager: 'bun@1.5.0', workspaces: ['packages/*', 'app', 'plugin'], trustedDependencies: ['esbuild'] })
  expect(manifest).not.toHaveProperty('engines.node')
  const env = { PATH: dirname(process.execPath), TMPDIR: process.env['TMPDIR'] }
  const result = await run(process.execPath, ['--no-env-file', '--no-install', 'run', 'test', '--list', 'packages/checks/src/factory/runtime-workspace.test.ts'], { in: ourRepository, env })
  expect(result.code).toBe(0)
  expect(result.out.split('\n')).toContain('packages/checks/src/factory/runtime-workspace.test.ts')
})
