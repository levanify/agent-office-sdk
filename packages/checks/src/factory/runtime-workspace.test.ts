import { readFile } from 'node:fs/promises'
import { dirname, join } from 'node:path'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { run } from '../../factory/closed/programs.ts'
import { ourRepository } from './small-repository.ts'

it('M07 runs the workspace test command with just the pinned Bun executable and its isolated libraries', async () => {
  const workspace = Schema.Struct({
    packageManager: Schema.String,
    engines: Schema.Record(Schema.String, Schema.String),
    workspaces: Schema.Array(Schema.String),
    trustedDependencies: Schema.Array(Schema.String),
  })
  const manifest = Schema.decodeUnknownSync(workspace)(
    JSON.parse(await readFile(join(ourRepository, 'package.json'), 'utf8')),
  )
  expect(manifest).toMatchObject({
    packageManager: 'bun@1.5.0',
    workspaces: ['packages/*', 'app', 'plugin'],
    trustedDependencies: ['esbuild'],
  })
  expect(manifest).not.toHaveProperty('engines.node')
  const env = { PATH: dirname(process.execPath), TMPDIR: process.env['TMPDIR'] }
  const result = await run(
    process.execPath,
    ['--no-env-file', '--no-install', 'run', 'test', '--list', 'packages/checks/src/factory/runtime-workspace.test.ts'],
    { in: ourRepository, env },
  )
  expect(result.code).toBe(0)
  expect(result.out.split('\n')).toContain('packages/checks/src/factory/runtime-workspace.test.ts')
})

it('M01 replays the printed short failure using only the installed Bun executable', async () => {
  const options = { in: ourRepository, env: { PATH: dirname(process.execPath), TMPDIR: process.env['TMPDIR'] } }
  const first = await run(
    process.execPath,
    ['--no-env-file', '--no-install', 'packages/checks/run/long.mjs', 'planted-fault', '--seed', '5', '--chains', '1'],
    options,
  )
  expect(first.code).toBe(1)
  const replay = /Play them with: bun (.+)/.exec(first.out)?.[1]
  expect(replay).toMatch(
    /^--no-env-file --no-install packages\/checks\/run\/long\.mjs planted-fault --seed 5 --length \d+ --only \d+,\d+,\d+$/,
  )
  if (replay === undefined) throw new Error('Missing replay command')
  const second = await run(process.execPath, replay.split(' '), options)
  expect(second.code).toBe(1)
  expect(second.out).toContain('planted-fault, seed 5: Three large numbers')
  expect(second.out).toContain('1 chains with 3 steps from seed 5 to 5, 1 wrong')
}, 240_000)

it('M07 prints commands for the workspace scripts when a factory command needs arguments', async () => {
  for (const command of ['repair', 'gate', 'ready', 'second-look', 'drill']) {
    const result = await run(process.execPath, ['--no-install', '--no-env-file', 'run', command], {
      in: ourRepository,
      env: { PATH: dirname(process.execPath) },
    })
    expect(result.code).toBe(2)
    expect(result.out).toContain('bun run ' + command + ' ')
    expect(result.out).not.toContain('pnpm ')
  }
})

it('M07 keeps the retired listener and WebSocket adapters out of the server workspace', async () => {
  const path = join(ourRepository, 'packages/server')
  const project = Schema.decodeUnknownSync(
    Schema.Struct({ dependencies: Schema.Record(Schema.String, Schema.String) }),
  )(JSON.parse(await readFile(join(path, 'package.json'), 'utf8')))
  expect(Object.keys(project.dependencies).filter((name) => name === '@hono/node-server' || name === 'ws')).toEqual([])
  await expect(readFile(join(path, 'src/live/ws.d.ts'))).rejects.toMatchObject({ code: 'ENOENT' })
})
