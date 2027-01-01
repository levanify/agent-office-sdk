import { parse } from 'yaml'
import { readFile } from 'node:fs/promises'
import { dirname, join } from 'node:path'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { taking } from '@office/core'
import { run } from '../../factory/closed/programs.ts'
import { ourRepository } from './small-repository.ts'

const step = Schema.Struct({
  uses: Schema.optional(Schema.String),
  with: Schema.optional(Schema.Record(Schema.String, Schema.Unknown)),
  run: Schema.optional(Schema.String),
})
const job = Schema.Struct({
  needs: Schema.optional(Schema.Array(Schema.String)),
  if: Schema.optional(Schema.String),
  strategy: Schema.optional(Schema.Struct({ matrix: Schema.Struct({ share: Schema.Array(Schema.Int) }) })),
  steps: Schema.Array(step),
})
const workflow = Schema.Struct({
  permissions: taking({ contents: Schema.Literal('read') }),
  jobs: Schema.Struct({ static: job, tests: job, build: job, check: job }),
})
const reachable = `${dirname(process.execPath)}:${process.env['PATH'] ?? ''}`
const jobs = async () =>
  Schema.decodeUnknownSync(workflow)(parse(await readFile(join(ourRepository, '.github/workflows/ci.yml'), 'utf8')))
    .jobs
const commandsOf = ({ steps }: typeof job.Type): readonly string[] => steps.flatMap((item) => item.run ?? [])
const manifest = async () =>
  Schema.decodeUnknownSync(Schema.Struct({ scripts: Schema.Record(Schema.String, Schema.String) }))(
    JSON.parse(await readFile(join(ourRepository, 'package.json'), 'utf8')),
  ).scripts

it('M04 pins every action and the Node version in every workflow', async () => {
  const folder = join(ourRepository, '.github')
  for (const file of [
    'workflows/ci.yml',
    'workflows/nightly.yml',
    'workflows/release.yml',
    'actions/engine/action.yml',
  ]) {
    const text = await readFile(join(folder, file), 'utf8')
    for (const [, action = ''] of text.matchAll(/uses: (\S+)/g))
      expect(action).toMatch(/^\.\/\.github\/|^[\w/-]+@[a-f0-9]{40}$/)
    for (const [, version] of text.matchAll(/node-version(.*)/g)) expect(version).toBe('-file: .node-version')
    for (const [, version] of text.matchAll(/bun-version: '(.+)'/g)) expect(version).toBe('1.5.0')
    expect(text).not.toMatch(/^\s*(?:- )?run:.*\bbunx?\b/m)
  }
})

it('M04 runs in CI both halves of the check that an agent runs, and lets nothing pass without every job', async () => {
  const its = await jobs(),
    scripts = await manifest(),
    { check, ...others } = its
  expect(scripts['check']).toBe('pnpm check:static && pnpm check:tests')
  expect(commandsOf(its.static)).toContain('pnpm check:static')
  const shares = its.tests.strategy?.matrix.share ?? [],
    tests = commandsOf(its.tests).find((command) => command.startsWith('pnpm check:tests '))
  expect(shares).toEqual(shares.map((_, i) => i + 1))
  expect(tests).toContain(`--share=\${{ matrix.share }}/${shares.length}`)
  for (const one of Object.values(others)) {
    expect(commandsOf(one)[0]).toBe('pnpm install --frozen-lockfile')
    expect(commandsOf(one).join('\n')).not.toMatch(/\b(?:bun|bunx|npx|vitest)\s/)
  }
  for (const required of ['@office/app', 'packaging/packages.mjs', 'app/src/server/start.ts', '/v1/description'])
    expect(commandsOf(its.build).some((command) => command.includes(required))).toBe(true)
  expect(check.needs?.toSorted()).toEqual(Object.keys(others).sort())
  expect(check.if).toBe('always()')
  const gate = commandsOf(check)[0] ?? ''
  const judged = (...results: readonly string[]) =>
    run('bash', ['-c', gate], {
      env: {
        PATH: process.env['PATH'],
        JOBS: JSON.stringify(Object.fromEntries(results.map((result, i) => [i, { result }]))),
      },
    })
  expect((await judged('success', 'success')).code).toBe(0)
  for (const bad of ['failure', 'cancelled', 'skipped']) expect((await judged('success', bad)).code).not.toBe(0)
})

it('M04 selects for a pull request tests of every package, the app, the server and the browser', async () => {
  const listed = await run('pnpm', ['check:tests', '--on=github', '--changed=HEAD', '--list'], { in: ourRepository })
  expect(listed.code).toBe(0)
  for (const module of ['core', 'ooxml', 'draw', 'sheet', 'deck', 'doc', 'server', 'react', 'office-addins', 'pdf'])
    expect(listed.out).toContain('packages/' + module + '/src/')
  for (const place of ['app/src/', 'packages/checks/src/server/', 'packages/checks/src/beside-chat/'])
    expect(listed.out).toContain(place)
})

it('M04 reaches the app build from CI and chat with the pinned pnpm command alone', async () => {
  const ci = commandsOf((await jobs()).build).find((command) => command.includes('@office/app'))
  const local = (await manifest())['chat']?.split(' && ')[0]?.replace(/^OFFICE_PAGE=chat /, '')
  for (const command of [ci, local]) {
    const args = command?.split(' ') ?? []
    expect(args[0]).toBe('pnpm')
    const help = await run('pnpm', [...args.slice(1), '--help'], {
      in: ourRepository,
      env: { PATH: reachable, TMPDIR: process.env['TMPDIR'], HOME: process.env['HOME'] },
    })
    expect(help.out).toContain('vite build [root]')
    expect(help.code).toBe(0)
  }
})

it('M07 uses one tested focused command in all six workstream prompts', async () => {
  const read = (file: string) => readFile(join(ourRepository, 'docs/coordination', file), 'utf8')
  const guide = await read('README.md')
  const stale: string[] = []
  for (const name of ['sheets', 'documents', 'charts', 'addins', 'boards', 'platform']) {
    const prompt = await read('prompts/' + name + '.md')
    if (!prompt.includes('../README.md#shared-workstation') || /\b(?:bun|npx|vitest)\s/.test(prompt)) stale.push(name)
  }
  expect(stale).toEqual([])
  const command = guide.match(/`(pnpm test --workers=1 --list [^\s`]+)`/)?.[1]?.split(' ') ?? []
  const args = command.slice(1)
  const result = await run('pnpm', args, { in: ourRepository })
  expect(result.code).toBe(0)
  expect(result.out).toContain('packages/core/src/')
  expect((await run('pnpm', [...args, 'missing-suite'], { in: ourRepository })).code).toBe(1)
})

it('C09 runs the guide compiler in a standalone customer project', async () => {
  const guide = await readFile(join(ourRepository, 'docs/guide/put-it-in-your-app.md'), 'utf8')
  const command = guide.match(/^npx tsc\b.*$/m)?.[0]?.split(' ') ?? []
  expect(command.slice(0, 2)).toEqual(['npx', 'tsc'])
  const { mkdtemp, rm, writeFile } = await import('node:fs/promises')
  const { tmpdir } = await import('node:os')
  const root = await mkdtemp(join(tmpdir(), 'native-guide-'))
  try {
    await writeFile(
      join(root, 'tsconfig.json'),
      JSON.stringify({ compilerOptions: { strict: true, types: [], noEmit: true }, files: ['example.ts'] }),
    )
    const invoke = () =>
      run(process.execPath, [join(ourRepository, 'node_modules/typescript/bin/tsc'), ...command.slice(2)], { in: root })
    await writeFile(join(root, 'example.ts'), 'export const good:number=1')
    expect((await invoke()).code).toBe(0)
    await writeFile(join(root, 'example.ts'), "export const bad:number='wrong'")
    const bad = await invoke()
    expect(bad.code).not.toBe(0)
    expect(bad.out).toContain('TS2322')
  } finally {
    await rm(root, { recursive: true, force: true })
  }
})
