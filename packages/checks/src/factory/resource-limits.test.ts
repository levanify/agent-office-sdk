import { traceCompiler } from './trace-compiler.ts'
import { copyFile, mkdir, mkdtemp, readFile, rm, writeFile, symlink } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { dirname, join } from 'node:path'
import { expect, it } from 'vitest'
import { run } from '../../factory/closed/programs.ts'

const probe = `
import { appendFileSync, existsSync, writeFileSync } from 'node:fs'
const args = process.argv.slice(2)
const job = process.argv[1].split('/').at(-1)
appendFileSync('steps', 'start ' + job + '\\n')
if (job === 'tests.ts') {
  const path = args.find(a => a.startsWith('--report=')).split('=')[1]
  writeFileSync(path, '{}')
  writeFileSync('args', args.join(' '))
}
if (job === 'expanded.ts') writeFileSync('report', existsSync(args[0]) ? args[0] : 'missing')
setTimeout(() => appendFileSync('steps', 'end ' + job + '\\n'), 40)
`
it('M07 bounds compiler and test concurrency while collecting every failure and removing the temporary report', async () => {
  const root = await mkdtemp(join(tmpdir(), 'office-serial-'))
  try {
    const scripts = 'packages/checks/run/'
    const install = async (path: string): Promise<void> => {
      const dest = join(root, path)
      await mkdir(dirname(dest), { recursive: true })
      if (path === scripts + 'check.mjs' || path === scripts + 'types.mjs')
        await copyFile(new URL('../../../../' + path, import.meta.url), dest)
      else await writeFile(dest, probe)
    }
    for (const file of ['check', 'types', 'lint', 'format', 'rules', 'capabilities'])
      await install(scripts + file + '.mjs')
    for (const file of [
      'packages/checks/factory/runtime/tests.ts',
      'packages/checks/factory/expanded.ts',
      'packages/checks/factory/inventory.ts',
    ])
      await install(file)
    await copyFile(new URL('../../../../package.json', import.meta.url), join(root, 'package.json'))
    await symlink(new URL('../../../../node_modules', import.meta.url), join(root, 'node_modules'))
    await traceCompiler(root, true)
    const result = await run(process.execPath, [scripts + 'check.mjs', 'bun run lint', 'bun run typecheck', '--all'], {
      in: root,
      env: { OFFICE_CHECK_SERIAL: '1' },
    })
    const read = (name: string): Promise<string> => readFile(join(root, name), 'utf8')
    expect(result.code).toBe(1)
    expect(result.out).toContain('typecheck: FAILED')
    expect(result.out).toContain('browser.ts(1,14): error TS2322')
    expect(result.out).toContain('expanded: passed')
    const steps = [
      'lint.mjs',
      'tsconfig.engine.json',
      'tsconfig.browser.json',
      'tsconfig.server.json',
      'tsconfig.beside.json',
      'rules.mjs',
      'format.mjs',
      'capabilities.mjs',
      'inventory.ts',
      'tests.ts',
      'expanded.ts',
    ]
    expect((await read('steps')).trim().split('\n')).toEqual(steps.flatMap((job) => ['start ' + job, 'end ' + job]))
    expect(await read('args')).toContain('--workers=1')
    const report = await read('report')
    expect(report).not.toBe('missing')
    await expect(readFile(report)).rejects.toMatchObject({ code: 'ENOENT' })
  } finally {
    await rm(root, { recursive: true, force: true })
  }
})
