import { copyFile, mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { dirname, join } from 'node:path'
import { expect, it } from 'vitest'
import { run } from '../../factory/closed/programs.ts'
import { successfulRun } from '../../factory/runtime/junit.ts'
import { ourRepository, SmallRepository } from './small-repository.ts'

it('M07 runs the checks side by side, each once, and all tests after them only when asked for everything', async () => {
  const root = await mkdtemp(join(tmpdir(), 'office-schedule-'))
  try {
    const scripts = 'packages/checks/run/',
      tests = 'packages/checks/factory/runtime/tests.ts'
    const probe = `
import { appendFileSync } from 'node:fs'
const step = process.argv[1].split('/').at(-1)
if (step === 'lint.mjs') appendFileSync('budget', String(process.env.GOMEMLIMIT))
appendFileSync('steps', 'start ' + step + '\\n')
await new Promise((go) => setTimeout(go, 300))
appendFileSync('steps', 'end ' + step + '\\n')
`
    const parts = ['types.mjs', 'rules.mjs', 'lint.mjs', 'format.mjs', 'capabilities.mjs'].map((part) => scripts + part)
    for (const file of [
      ...parts,
      tests,
      'packages/checks/factory/expanded.ts',
      'packages/checks/factory/inventory.ts',
    ]) {
      await mkdir(dirname(join(root, file)), { recursive: true })
      await writeFile(join(root, file), probe)
    }
    for (const file of ['package.json', scripts + 'check.mjs'])
      await copyFile(join(ourRepository, file), join(root, file))
    const steps = async (...asked: readonly string[]): Promise<readonly string[]> => {
      await rm(join(root, 'steps'), { force: true })
      expect(
        (
          await run(process.execPath, [scripts + 'check.mjs', 'bun run lint', 'bun run typecheck', ...asked], {
            in: root,
            env: {},
          })
        ).code,
      ).toBe(0)
      return (await readFile(join(root, 'steps'), 'utf8')).trim().split('\n')
    }
    const quick = await steps(),
      once = ['capabilities.mjs', 'expanded.ts', 'format.mjs', 'inventory.ts', 'lint.mjs', 'rules.mjs', 'types.mjs']
    expect(quick.slice(0, 2).every((line) => line.startsWith('start '))).toBe(true)
    expect(quick.filter((line) => line.startsWith('end ')).sort()).toEqual(once.map((name) => 'end ' + name))
    expect(await readFile(join(root, 'budget'), 'utf8')).toBe('1536MiB')
    const all = await steps('--all')
    expect(all.slice(-4)).toEqual(['start tests.ts', 'end tests.ts', 'start expanded.ts', 'end expanded.ts'])
    expect(all).toHaveLength(2 * (once.length + 1))
  } finally {
    await rm(root, { recursive: true, force: true })
  }
})

it('M07 overlaps isolated files but opens one browser at a time with two workers', async () => {
  const repo = await SmallRepository.make()
  try {
    const runner = join(ourRepository, 'packages/checks/factory/runtime/tests.ts')
    const files = ['beside-chat/a', 'beside-chat/b', 'server/one', 'server/two'].map(
      (file) => 'packages/checks/src/' + file + '.test.ts',
    )
    const source = (id: number) => `
import { appendFileSync, existsSync, writeFileSync } from 'node:fs'
import { expect, it } from 'vitest'
it('M07 confirms isolated execution', async () => {
  const id = ${id}
  appendFileSync('steps', 'start ' + id + '\\n')
  if (id < 2) await new Promise((go) => setTimeout(go, 300))
  else {
    writeFileSync('ready-' + id, 'yes')
    for (let n = 0; n < 150 && !existsSync('ready-' + (5 - id)); n++) await new Promise((go) => setTimeout(go, 20))
    expect(existsSync('ready-' + (5 - id))).toBe(true)
  }
  appendFileSync('steps', 'end ' + id + '\\n')
})
`
    await repo.put(Object.fromEntries(files.map((file, i) => [file, source(i)])))
    const report = join(repo.folder, 'results.xml')
    const trial = await run(
      process.execPath,
      ['--no-env-file', '--no-install', runner, '--workers=2', '--report=' + report, ...files],
      { in: repo.folder, env: { ...process.env, OFFICE_CHECK_SERIAL: '0' } },
    )
    expect(trial.code).toBe(0)
    expect(
      successfulRun(await readFile(report, 'utf8'))
        .details.map(({ file }) => file)
        .sort(),
    ).toEqual(files)
    const events = (await readFile(join(repo.folder, 'steps'), 'utf8')).trim().split('\n'),
      browsers = events.filter((line) => /[01]$/.test(line))
    expect(browsers).toEqual(['start 0', 'end 0', 'start 1', 'end 1'])
  } finally {
    await repo.remove()
  }
})

it('M07 runs Excel and PowerPoint pane builds without overlapping their shared browser budget', async () => {
  const repo = await SmallRepository.make()
  try {
    const files = ['excel/window', 'powerpoint/pending'].map(
      (part) => 'packages/office-addins/src/' + part + '.test.ts',
    )
    const fixture = `
import { appendFileSync } from 'node:fs'
import { it } from 'vitest'
it('H14 visits a pane',async()=>{
 appendFileSync('launches','open\\n')
 await new Promise((go) => setTimeout(go, 500))
 appendFileSync('launches','closed\\n')
})
`
    await repo.put(Object.fromEntries(files.map((file) => [file, fixture])))
    const runner = join(ourRepository, 'packages/checks/factory/runtime/tests.ts')
    const result = await run(process.execPath, ['--no-env-file', '--no-install', runner, '--workers=2', ...files], {
      in: repo.folder,
      env: { ...process.env, OFFICE_CHECK_SERIAL: '0' },
    })
    expect(result.code).toBe(0)
    expect(await readFile(join(repo.folder, 'launches'), 'utf8')).toBe('open\nclosed\nopen\nclosed\n')
  } finally {
    await repo.remove()
  }
})
