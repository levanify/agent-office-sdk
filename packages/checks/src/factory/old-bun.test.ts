import { copyFile, mkdir, mkdtemp, readdir, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { run } from '../../factory/closed/programs.ts'

it('M07 stops the type check on a Bun that is too old, before it starts another program', async () => {
  const root = await mkdtemp(join(tmpdir(), 'office-old-bun-'))
  try {
    const folder = join(root, 'packages/checks/run')
    await mkdir(folder, { recursive: true })
    await copyFile(new URL('../../run/types.mjs', import.meta.url), join(folder, 'types.mjs'))
    const runInPlaceOfAMissingCommand = { check: 'touch started-again' }
    await writeFile(
      join(root, 'package.json'),
      JSON.stringify({ engines: { bun: '99.0.0' }, scripts: runInPlaceOfAMissingCommand }),
    )
    const result = await run(process.execPath, ['packages/checks/run/types.mjs'], { in: root })
    expect(result.code).toBe(1)
    expect(result.out).toContain('The type check needs Bun 99.0.0 or newer')
    expect(await readdir(root)).not.toContain('started-again')
  } finally {
    await rm(root, { recursive: true, force: true })
  }
})
