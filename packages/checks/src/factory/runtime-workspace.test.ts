import { readFile } from 'node:fs/promises'
import { dirname, join } from 'node:path'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { parse } from 'yaml'
import { run } from '../../factory/closed/programs.ts'
import { ourRepository } from './small-repository.ts'

const reachable = `${dirname(process.execPath)}:${process.env['PATH'] ?? ''}`
it('M07 runs the workspace test command with the pinned Node and pnpm and nothing else', async () => {
  const read = (file: string) => readFile(join(ourRepository, file), 'utf8'),
    manifest = Schema.decodeUnknownSync(
      Schema.Struct({ packageManager: Schema.String, engines: Schema.Record(Schema.String, Schema.String) }),
    )(JSON.parse(await read('package.json'))),
    pinned = (await read('.node-version')).trim()
  expect(manifest.packageManager).toMatch(/^pnpm@\d+\.\d+\.\d+$/)
  expect(manifest.engines).toEqual({ node: '>=' + (pinned.split('.')[0] ?? '') })
  expect(process.versions.node).toBe(pinned)
  expect(parse(await read('pnpm-workspace.yaml'))).toEqual({
    packages: ['packages/*', 'app', 'plugin'],
    onlyBuiltDependencies: ['esbuild'],
  })
  const result = await run('pnpm', ['test', '--list', 'packages/checks/src/factory/runtime-workspace.test.ts'], {
    in: ourRepository,
    env: { PATH: reachable, TMPDIR: process.env['TMPDIR'], HOME: process.env['HOME'] },
  })
  expect(result.code).toBe(0)
  expect(result.out.split('\n')).toContain('packages/checks/src/factory/runtime-workspace.test.ts')
})

it('M01 replays the printed short failure using only the installed Node', async () => {
  const options = { in: ourRepository, env: { PATH: dirname(process.execPath), TMPDIR: process.env['TMPDIR'] } }
  const first = await run(
    process.execPath,
    ['packages/checks/run/long.mjs', 'planted-fault', '--seed', '5', '--chains', '1'],
    options,
  )
  expect(first.code).toBe(1)
  const replay = /Play them with: node (.+)/.exec(first.out)?.[1]
  expect(replay).toMatch(/^packages\/checks\/run\/long\.mjs planted-fault --seed 5 --length \d+ --only \d+,\d+,\d+$/)
  if (replay === undefined) throw new Error('Missing replay command')
  const second = await run(process.execPath, replay.split(' '), options)
  expect(second.code).toBe(1)
  expect(second.out).toContain('planted-fault, seed 5: Three large numbers')
  expect(second.out).toContain('1 chains with 3 steps from seed 5 to 5, 1 wrong')
}, 240_000)

it('M07 prints commands for the workspace scripts when a factory command needs arguments', async () => {
  for (const command of ['repair', 'gate', 'ready', 'second-look', 'drill']) {
    const result = await run('pnpm', [command], {
      in: ourRepository,
      env: { PATH: reachable, HOME: process.env['HOME'] },
    })
    expect(result.code).toBe(2)
    expect(result.out).toContain('pnpm ' + command + ' ')
    expect(result.out).not.toMatch(/\bbun\b/)
  }
})

it('M07 keeps the retired listener adapter and its own types out of the server workspace', async () => {
  const path = join(ourRepository, 'packages/server')
  const project = Schema.decodeUnknownSync(
    Schema.Struct({ dependencies: Schema.Record(Schema.String, Schema.String) }),
  )(JSON.parse(await readFile(join(path, 'package.json'), 'utf8')))
  expect(Object.keys(project.dependencies)).not.toContain('@hono/node-server')
  await expect(readFile(join(path, 'src/live/ws.d.ts'))).rejects.toMatchObject({ code: 'ENOENT' })
})
