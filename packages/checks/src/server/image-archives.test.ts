import { spawnSync } from 'node:child_process'
import { cp, mkdir, mkdtemp, readdir, readFile, rm, symlink, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { version } from './release-version.ts'

it('V01 installs only the server dependency graph from offline Office archives [cap:WORK-H4]', async () => {
  const root = join(import.meta.dirname, '../../../..')
  const folder = await mkdtemp(join(tmpdir(), 'office-image-archives-'))
  const build = join(folder, 'packaging')
  const dist = join(build, 'dist')
  const image = join(dist, 'image')
  const env = { HOME: folder, PATH: folder, BUN_INSTALL_CACHE_DIR: join(folder, 'cache') }
  const stage = () =>
    spawnSync(
      process.execPath,
      ['--no-env-file', '--no-install', 'packaging/image.mjs', '--offline', '--platform', 'linux/arm64'],
      { cwd: folder, encoding: 'utf8', env, timeout: 15000 },
    )
  const manifest = (name: string) => join(dist, 'packages', name, 'package.json')
  const pack = async (name: string, code: string, dependencies: Readonly<Record<string, string>>) => {
    const dir = join(dist, 'packages', name)
    await mkdir(dir, { recursive: true })
    await writeFile(
      manifest(name),
      JSON.stringify({ name: '@office/' + name, version, type: 'module', main: 'index.js', dependencies }),
    )
    await writeFile(join(dir, 'index.js'), code)
    const result = spawnSync(
      process.execPath,
      ['--no-env-file', 'pm', 'pack', '--ignore-scripts', '--destination', join(dist, 'archives')],
      { cwd: dir, env, encoding: 'utf8' },
    )
    expect(result.status).toBe(0)
  }
  try {
    await cp(join(root, 'packaging'), build, { recursive: true, filter: (path) => !path.endsWith('/dist') })
    await symlink(join(root, 'app'), join(folder, 'app'))
    await symlink(join(root, 'node_modules'), join(folder, 'node_modules'))
    await mkdir(join(dist, 'archives'), { recursive: true })
    await writeFile(join(dist, 'THIRD-PARTY-LICENCES.txt'), 'test notices')
    await pack('server', "export {title} from '@office/pdf'", { '@office/pdf': version })
    await pack('pdf', "export {title} from '@office/palette'", { '@office/palette': version })
    await pack('palette', "export const title='from local palette'", {})
    await pack('unrelated', 'export const other=true', {})
    const built = stage()
    expect(built.stderr).toContain('without it the server cannot draw pictures')
    const programs = (await readdir(join(image, 'server'))).filter((name) => name.endsWith('.js')),
      wanted = new Set<string>()
    for (const name of programs)
      for (const [, next = ''] of (await readFile(join(image, 'server', name), 'utf8')).matchAll(/from "\.\/([^"]+)"/g))
        wanted.add(next)
    expect(wanted.size).toBeGreaterThan(5)
    expect([...wanted].filter((name) => !programs.includes(name))).toEqual([])
    expect(built.status).not.toBe(0)
    const installed = spawnSync(
      process.execPath,
      ['--no-env-file', '--no-install', '-e', "import {title} from '@office/server'; console.log(title)"],
      { cwd: image, env, encoding: 'utf8' },
    )
    expect(installed.stdout.trim()).toBe('from local palette')
    expect(installed.status).toBe(0)
    const card = await readFile(join(image, 'package.json'), 'utf8')
    expect(card).not.toContain('unrelated')
    expect(card).toContain(`file:archives/office-pdf-${version}.tgz`)
    expect(card).toContain(`file:archives/office-palette-${version}.tgz`)
    const correct = await readFile(manifest('palette'), 'utf8')
    for (const invalid of [correct.replace(version, '0.0.1'), correct.replace('palette', 'another')]) {
      await writeFile(manifest('palette'), invalid)
      expect(stage().stderr).toContain(`Expected @office/palette@${version}`)
    }
    await writeFile(manifest('palette'), correct)
    await rm(join(dist, 'archives', `office-palette-${version}.tgz`))
    const missing = stage()
    expect(missing.status).not.toBe(0)
    expect(missing.stderr).toContain(`office-palette-${version}.tgz`)
    await expect(readFile(join(image, 'package.json'))).rejects.toMatchObject({ code: 'ENOENT' })
  } finally {
    await rm(folder, { recursive: true, force: true })
  }
})
