import { copyFile, mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { dirname, join } from 'node:path'
import { expect, it } from 'vitest'
import { run } from '../../factory/closed/programs.ts'

const probe = `
import { appendFileSync, existsSync, writeFileSync } from 'node:fs'
const args = process.argv.slice(2)
const name = process.argv[1].split('/').at(-1)
const job = name === 'tsc' ? args[1] : name
appendFileSync('steps', 'start ' + job + '\\n')
if (job === 'vitest.mjs') {
  const path = args.find(a => a.startsWith('--outputFile.json=')).split('=')[1]
  writeFileSync(path, '{}')
  writeFileSync('args', args.join(' '))
}
if (job === 'expanded.ts') writeFileSync('report', existsSync(args[0]) ? args[0] : 'missing')
if (job === 'tsconfig.browser.json') process.exitCode = 1
setTimeout(() => appendFileSync('steps', 'end ' + job + '\\n'), 40)
`
it('M07 bounds compiler and test concurrency while collecting every failure and removing the temporary report', async () => {
  const root = await mkdtemp(join(tmpdir(), 'office-serial-'))
  try {
    const scripts = 'packages/checks/run/'
    const install = async (path: string): Promise<void> => {
      const dest = join(root, path)
      await mkdir(dirname(dest), { recursive: true })
      if (path === scripts + 'check.mjs' || path === scripts + 'types.mjs') await copyFile(new URL('../../../../' + path, import.meta.url), dest)
      else await writeFile(dest, probe)
    }
    for (const file of ['check', 'types', 'lint', 'rules', 'capabilities']) await install(scripts + file + '.mjs')
    for (const file of ['node_modules/typescript/bin/tsc', 'node_modules/vitest/vitest.mjs', 'packages/checks/factory/expanded.ts']) await install(file)
    await writeFile(join(root, 'node_modules/typescript/package.json'), '{"type":"module"}')
    const result = await run(process.execPath, [scripts + 'check.mjs'], { in: root, env: { OFFICE_CHECK_SERIAL: '1' } })
    const read = (name: string): Promise<string> => readFile(join(root, name), 'utf8')
    expect(result.code).toBe(1)
    expect(result.out).toContain('types: FAILED')
    expect(result.out).toContain('expanded: passed')
    const steps = ['rules.mjs', 'tsconfig.engine.json', 'tsconfig.browser.json', 'tsconfig.server.json', 'lint.mjs', 'capabilities.mjs', 'vitest.mjs', 'expanded.ts']
    expect((await read('steps')).trim().split('\n')).toEqual(steps.flatMap((job) => ['start ' + job, 'end ' + job]))
    expect(await read('args')).toContain('--maxWorkers=1')
    const report = await read('report')
    expect(report).not.toBe('missing')
    await expect(readFile(report)).rejects.toMatchObject({ code: 'ENOENT' })
  } finally {
    await rm(root, { recursive: true, force: true })
  }
})
