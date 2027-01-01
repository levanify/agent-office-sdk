import { mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { expect, it, vi } from 'vitest'
import { freshCopy } from '../../factory/closed/fresh-copy.ts'
import { must } from '../../factory/closed/programs.ts'

it('M08 shares one copy of the libraries between places, and makes a new one when files of it are gone', async () => {
  const folder = await mkdtemp(join(tmpdir(), 'libraries-')),
    repository = join(folder, 'repository'),
    git = (...args: readonly string[]) =>
      must('git', ['-c', 'user.name=t', '-c', 'user.email=t@localhost', '-c', 'commit.gpgsign=false', ...args], {
        in: repository,
      })
  vi.stubEnv('FACTORY_PLACES', join(folder, 'places'))
  try {
    for (const name of ['one', 'two']) {
      await mkdir(join(repository, 'node_modules/.pnpm', name), { recursive: true })
      await writeFile(join(repository, 'node_modules/.pnpm', name, 'index.js'), name)
    }
    await mkdir(join(repository, 'packages'))
    await writeFile(join(repository, 'packages/kept.txt'), 'kept')
    await writeFile(join(repository, 'pnpm-lock.yaml'), '{}')
    await writeFile(join(repository, '.gitignore'), 'node_modules\n')
    await git('init', '--quiet')
    await git('add', '-A')
    await git('commit', '--quiet', '-m', 'first')
    const copy = async () => (await freshCopy({ repository, commit: 'HEAD' })).libraries,
      first = await copy()
    expect(await copy()).toBe(first)
    await rm(join(first, 'two/index.js'))
    const whole = await copy()
    expect(await readFile(join(whole, 'two/index.js'), 'utf8')).toBe('two')
    expect(await copy()).toBe(whole)
  } finally {
    vi.unstubAllEnvs()
    await rm(folder, { recursive: true, force: true })
  }
}, 60_000)
