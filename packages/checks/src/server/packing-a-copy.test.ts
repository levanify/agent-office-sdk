import { execFile } from 'node:child_process'
import { cp, mkdir, mkdtemp, readdir, realpath, rm, symlink, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { saying } from './test-office.ts'

const real = fileURLToPath(new URL('../../../../', import.meta.url)), names = ['core', 'ooxml', 'draw', 'sheet', 'deck', 'doc', 'server', 'react'] as const

describe('packing a copy of the repository', () => {
  let folder: string, first: string, second: string
  const copy = async (name: string): Promise<string> => {
    const root = join(folder, name)
    for (const part of names) { await mkdir(join(root, 'packages', part, 'src'), { recursive: true }); await writeFile(join(root, 'packages', part, 'src/public.ts'), `export const name = '${part}'\n`) }
    await cp(join(real, 'packaging'), join(root, 'packaging'), { recursive: true, filter: (path) => !path.endsWith('/dist') })
    await cp(join(real, 'tsconfig.base.json'), join(root, 'tsconfig.base.json'))
    await mkdir(join(root, 'app'))
    await cp(join(real, 'app/package.json'), join(root, 'app/package.json'))
    for (const libraries of ['node_modules', 'app/node_modules']) await symlink(join(real, libraries), join(root, libraries))
    return root
  }
  const packs = (root: string): Promise<{ readonly code: unknown; readonly text: string }> => new Promise((go) => { execFile(process.execPath, ['packaging/packages.mjs'], { cwd: root }, (error, _, text) => { go({ code: error?.code, text }) }) })
  const filesOf = async (root: string): Promise<readonly string[]> => (await readdir(root, { recursive: true, withFileTypes: true })).map((file) => join(file.parentPath, file.name)).sort()
  beforeAll(async () => {
    folder = await realpath(await mkdtemp(join(tmpdir(), 'office-two-')))
    first = await copy('first')
    second = await copy('second')
  })
  afterAll(async () => { await rm(folder, { recursive: true, force: true }) })
  const packsAndWrites = async (): Promise<{ readonly code: unknown; readonly text: string; readonly wrote: boolean }> => {
    const all = async (): Promise<string> => [...await filesOf(first), ...await filesOf(second)].join(), before = await all(), done = await packs(second)
    return { ...done, wrote: await all() !== before }
  }

  it('V01 stops before it writes anything when a file takes its code from another copy, and names that file', async () => {
    const trial = join(second, 'packages/deck/src/trial.ts')
    await writeFile(trial, `export { name } from '${join(first, 'packages/deck/src/public.ts')}'\n`)
    expect(await packsAndWrites()).toEqual({ code: 1, text: saying(join(first, 'packages/deck/src/public.ts')), wrote: false })
    await rm(trial)
  }, 120_000)
  it('V01 stops before it writes anything when a package is only a link to another copy', async () => {
    await rm(join(second, 'packages/doc'), { recursive: true })
    await symlink(join(first, 'packages/doc'), join(second, 'packages/doc'))
    expect(await packsAndWrites()).toEqual({ code: 1, text: saying(join(first, 'packages/doc/src/public.ts')), wrote: false })
    await rm(join(second, 'packages/doc'))
    await cp(join(first, 'packages/doc'), join(second, 'packages/doc'), { recursive: true })
  }, 120_000)
  it('V01 goes on from there when every file is its own, also with the libraries in another place', async () => {
    expect(await packsAndWrites()).toEqual({ code: 1, text: saying('The app is not built yet'), wrote: false })
  }, 120_000)
})
