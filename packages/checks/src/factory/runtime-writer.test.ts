import { mkdtemp, readdir, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { run } from '../../factory/closed/programs.ts'
import { ourRepository } from './small-repository.ts'

it('M01 refuses a directly started synthetic writer before it produces any files', async () => {
  const folder = await mkdtemp(join(tmpdir(), 'office-writer-'))
  try {
    const result = await run(process.execPath, ['--no-env-file', '--no-install', 'packages/checks/run/write-invented.mjs', '--into', folder, '--small', '0'], { in: ourRepository })
    expect(result.code).toBe(1)
    expect(result.out).toContain('may read the licensed models')
    expect(await readdir(folder)).toEqual([])
  } finally {
    await rm(folder, { recursive: true, force: true })
  }
})
