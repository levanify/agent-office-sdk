import { expect, it } from 'vitest'
import { run } from '../../factory/closed/programs.ts'
import { ourRepository } from './small-repository.ts'

it('N02 M04 refuses invalid model concurrency before loading customer files or starting comparisons [cap:WORK-G1]', async () => {
  for (const value of ['0', '5', '-1', '1.5', 'all']) {
    const result = await run(
      process.execPath,
      ['--no-env-file', '--no-install', 'packages/checks/factory/model-check.ts', '--chains', '1', '--workers', value],
      { in: ourRepository },
    )
    expect(result.code).not.toBe(0)
    expect(result.out.includes('Choose one to four model workers')).toBe(true)
  }
})
