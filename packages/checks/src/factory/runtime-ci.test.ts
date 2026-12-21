import { readFile } from 'node:fs/promises'
import { dirname, join } from 'node:path'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { run } from '../../factory/closed/programs.ts'
import { ourRepository } from './small-repository.ts'

const step = z.object({
  uses: z.string().optional(),
  with: z.record(z.string(), z.unknown()).optional(),
  run: z.string().optional(),
})
const workflow = z.object({
  permissions: z.strictObject({ contents: z.literal('read') }),
  jobs: z.object({ verify: z.object({ steps: z.array(step) }) }),
})
const instructions = async () =>
  workflow.parse(Bun.YAML.parse(await readFile(join(ourRepository, '.github/workflows/ci.yml'), 'utf8'))).jobs.verify
    .steps

it('M04 uses a pinned Bun install and the complete verification sequence in CI', async () => {
  const steps = await instructions()
  const setup = steps.find((item) => item.uses?.startsWith('oven-sh/setup-bun@'))
  expect(setup?.uses).toMatch(/^oven-sh\/setup-bun@[a-f0-9]{40}$/)
  expect(setup?.with?.['bun-version']).toBe('1.5.0')
  const commands = steps.flatMap((item) => item.run ?? [])
  expect(commands[0]).toBe('bun install --frozen-lockfile')
  expect(commands.join('\n')).not.toMatch(/\b(?:pnpm|npx|vitest|node)\s/)
  for (const required of [
    'run check:types',
    'run check:lint',
    'run check:format',
    'run/rules.mjs',
    'run/capabilities.mjs',
    'factory/expanded.ts',
    'run test ',
    '@office/app',
    'packaging/packages.mjs',
    'app/src/server/start.ts',
    '/v1/description',
  ]) {
    expect(commands.some((command) => command.includes(required))).toBe(true)
  }
})

it('M04 resolves the CI test selection with the isolated runner and includes the packaging and engine cases', async () => {
  const test = (await instructions()).find((item) => item.run?.startsWith('bun run test '))?.run
  expect(test).toBeDefined()
  const targets = test?.trim().split(/\s+/).slice(3) ?? []
  expect(targets.length).toBeGreaterThan(0)
  const listed = await run(process.execPath, ['--no-env-file', '--no-install', 'run', 'test', '--list', ...targets], {
    in: ourRepository,
  })
  expect(listed.code).toBe(0)
  expect(listed.out).toContain('packages/checks/src/server/packing-a-copy.test.ts')
  for (const module of [
    'core',
    'ooxml',
    'draw',
    'sheet',
    'deck',
    'doc',
    'server',
    'react',
    'board',
    'table',
    'office-addins',
    'pdf',
  ])
    expect(listed.out).toContain('packages/' + module + '/src/')
  expect(listed.out).toContain('app/src/')
})

it('M04 reaches the app build from CI and chat with the pinned Bun command alone', async () => {
  const manifest = z
    .object({ scripts: z.object({ chat: z.string() }) })
    .parse(JSON.parse(await readFile(join(ourRepository, 'package.json'), 'utf8')))
  const ci = (await instructions()).find((item) => item.run?.includes('@office/app'))?.run
  const local = manifest.scripts.chat.split(' && ')[0]?.replace(/^OFFICE_PAGE=chat /, '')
  for (const command of [ci, local]) {
    const args = command?.split(' ') ?? []
    expect(args[0]).toBe('bun')
    const help = await run(process.execPath, [...args.slice(1), '--help'], {
      in: ourRepository,
      env: { PATH: dirname(process.execPath), TMPDIR: process.env['TMPDIR'] },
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
    if (!prompt.includes('../README.md#shared-workstation') || /\b(?:node|pnpm|vitest)\s/.test(prompt)) stale.push(name)
  }
  expect(stale).toEqual([])
  const command = guide.match(/`(bun run test --workers=1 --list [^\s`]+)`/)?.[1]?.split(' ') ?? []
  expect(command[0]).toBe('bun')
  const args = command.slice(1)
  const result = await run(process.execPath, args, { in: ourRepository })
  expect(result.code).toBe(0)
  expect(result.out).toContain('packages/core/src/')
  expect((await run(process.execPath, [...args, 'missing-suite'], { in: ourRepository })).code).toBe(1)
})

it('C09 runs the guide compiler in a standalone customer project with no compiler package installed', async () => {
  const guide = await readFile(join(ourRepository, 'docs/guide/put-it-in-your-app.md'), 'utf8')
  const command = guide.match(/^bun .*\b(?:tsc|check)\b.*$/m)?.[0]?.split(' ') ?? []
  expect(command[0]).toBe('bun')
  const { mkdtemp, rm, writeFile } = await import('node:fs/promises')
  const { tmpdir } = await import('node:os')
  const root = await mkdtemp(join(tmpdir(), 'native-guide-'))
  try {
    await writeFile(
      join(root, 'tsconfig.json'),
      JSON.stringify({ compilerOptions: { strict: true, types: [], noEmit: true }, files: ['example.ts'] }),
    )
    const invoke = () =>
      run(process.execPath, command.slice(1), { in: root, env: { HOME: root, PATH: dirname(process.execPath) } })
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
