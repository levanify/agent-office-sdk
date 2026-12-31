import { copyFile, mkdir, mkdtemp, readdir, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { dirname, join } from 'node:path'
import { expect, it } from 'vitest'
import { run } from '../../factory/closed/programs.ts'
import { ourRepository } from './small-repository.ts'

it('M04 keeps workspace environment files out of every check stage and removes temporary reports', async () => {
  const root = await mkdtemp(join(tmpdir(), 'office-variables-'))
  const env = {
    PATH: dirname(process.execPath),
    HOME: root,
    TMPDIR: root,
    OFFICE_CHECK_SERIAL: '1',
    OFFICE_EXPLICIT: 'set',
  }
  try {
    const stages = [
      'scripts/standard.mjs',
      ...[
        'run/rules.mjs',
        'run/types.mjs',
        'run/lint.mjs',
        'run/format.mjs',
        'run/capabilities.mjs',
        'factory/inventory.ts',
        'factory/runtime/tests.ts',
        'factory/expanded.ts',
      ].map((stage) => 'packages/checks/' + stage),
    ]
    for (const stage of stages) {
      const file = join(root, stage)
      await mkdir(dirname(file), { recursive: true })
      await writeFile(
        file,
        [
          "if (process.env.OFFICE_EXPLICIT !== 'set') throw Error('Missing explicit value')",
          "console.log(process.env.OFFICE_IMPLICIT === undefined ? 'isolated' : 'read file')",
          "if (process.env.OFFICE_REFUSE && import.meta.path.endsWith('/lint.mjs')) process.exitCode = 1",
        ].join('\n'),
      )
    }
    for (const path of ['package.json', 'bunfig.toml', 'packages/checks/run/check.mjs'])
      await copyFile(join(ourRepository, path), join(root, path))
    await writeFile(join(root, '.env'), 'OFFICE_IMPLICIT=marker\n')
    const checked = await run(process.execPath, ['run', 'check'], { in: root, env })
    expect(checked.code).toBe(0)
    expect(checked.out.match(/isolated|read file/g)).toEqual(stages.map(() => 'isolated'))
    await rm(join(root, 'bunfig.toml'))
    const direct = await run(
      process.execPath,
      ['--no-env-file', '--no-install', 'packages/checks/run/check.mjs', 'bun run lint', 'bun run typecheck', '--all'],
      {
        in: root,
        env: { ...env, OFFICE_REFUSE: '1' },
      },
    )
    expect(direct.code).toBe(1)
    expect(direct.out).toContain('lint: FAILED')
    expect(direct.out.match(/isolated|read file/g)).toEqual(stages.slice(1).map(() => 'isolated'))
    expect((await readdir(root)).filter((name) => name.startsWith('office-check-'))).toEqual([])
  } finally {
    await rm(root, { recursive: true, force: true })
  }
})
