import { traceCompiler } from './trace-compiler.ts'
import { copyFile, mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { dirname, join } from 'node:path'
import { expect, it } from 'vitest'
import { run } from '../../factory/closed/programs.ts'
import { successfulRun } from '../../factory/runtime/junit.ts'
import { ourRepository, SmallRepository } from './small-repository.ts'

it('M07 completes each expensive check and compiler before starting the next even with parallel tests enabled', async () => {
  const root = await mkdtemp(join(tmpdir(), 'office-schedule-'))
  try {
    const scripts = 'packages/checks/run/'
    const probe = `
import { appendFileSync } from 'node:fs'
const step = process.argv[1].split('/').at(-1)
if (step === 'lint.mjs') appendFileSync('budget', String(process.env.GOMEMLIMIT))
if (process.argv.includes('--workers=1')) throw new Error('Unexpected serial mode')
appendFileSync('steps', 'start ' + step + '\\n')
await Bun.sleep(50)
appendFileSync('steps', 'end ' + step + '\\n')
`
    for (const file of ['check.mjs', 'types.mjs', 'rules.mjs', 'lint.mjs', 'format.mjs', 'capabilities.mjs']
      .map((part) => scripts + part)
      .concat([
        'packages/checks/factory/runtime/tests.ts',
        'packages/checks/factory/expanded.ts',
        'packages/checks/factory/inventory.ts',
      ])) {
      const path = join(root, file)
      await mkdir(dirname(path), { recursive: true })
      if (file === scripts + 'check.mjs' || file === scripts + 'types.mjs')
        await copyFile(join(ourRepository, file), path)
      else await writeFile(path, probe)
    }
    await traceCompiler(root, false)
    const result = await run(process.execPath, [scripts + 'check.mjs'], { in: root, env: {} })
    expect(result.code).toBe(0)
    expect(await readFile(join(root, 'budget'), 'utf8')).toBe('1536MiB')
    const expected = [
      'rules.mjs',
      'tsconfig.engine.json',
      'tsconfig.browser.json',
      'tsconfig.server.json',
      'lint.mjs',
      'format.mjs',
      'capabilities.mjs',
      'inventory.ts',
      'tests.ts',
      'expanded.ts',
    ]
    expect((await readFile(join(root, 'steps'), 'utf8')).trim().split('\n')).toEqual(
      expected.flatMap((name) => ['start ' + name, 'end ' + name]),
    )
  } finally {
    await rm(root, { recursive: true, force: true })
  }
})

it('M07 overlaps isolated files but runs shared browser fixtures alone with complete results', async () => {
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
  if (id < 2) await Bun.sleep(300)
  else {
    writeFileSync('ready-' + id, 'yes')
    for (let n = 0; n < 150 && !existsSync('ready-' + (5 - id)); n++) await Bun.sleep(20)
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
    const events = (await readFile(join(repo.folder, 'steps'), 'utf8')).trim().split('\n')
    expect(events.slice(0, 4)).toEqual(['start 0', 'end 0', 'start 1', 'end 1'])
    expect(events.slice(4, 6).sort()).toEqual(['start 2', 'start 3'])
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
 await Bun.sleep(500)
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
