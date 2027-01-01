import { parse } from 'yaml'
import { execFile, spawnSync } from 'node:child_process'
import { cp, mkdir, mkdtemp, readFile, rm, symlink, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { promisify } from 'node:util'
import { it, expect } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { version } from './release-version.ts'

it('V01 ships the private Compose worker and its dependencies without exposing them as SDK exports [cap:WORK-H4]', async () => {
  const root = join(import.meta.dirname, '../../../..')
  const folder = await mkdtemp(join(tmpdir(), 'office-worker-package-'))
  const run = promisify(execFile)
  try {
    for (const part of ['packaging', 'app/package.json', 'LICENSE', 'tsconfig.base.json', 'effect.json'])
      await cp(join(root, part), join(folder, part), { recursive: true, filter: (file) => !file.endsWith('/dist') })
    for (const part of ['node_modules', 'app/node_modules']) await symlink(join(root, part), join(folder, part))
    for (const name of ['core', 'ooxml', 'draw', 'sheet', 'deck', 'doc', 'react', 'server']) {
      const dir = join(folder, 'packages', name)
      await mkdir(join(dir, 'src'), { recursive: true })
      await writeFile(
        join(dir, 'src/public.ts'),
        name === 'core' ? 'export const isPreview=()=>false' : 'export const value=1',
      )
      await writeFile(join(dir, 'README.md'), name)
      const manifest = Schema.decodeUnknownSync(giving({ name: Schema.String }))(
        JSON.parse(await readFile(join(root, 'packages', name, 'package.json'), 'utf8')),
      )
      await writeFile(
        join(dir, 'package.json'),
        JSON.stringify({ ...manifest, exports: { '.': './src/public.ts' }, dependencies: {} }),
      )
    }
    for (const part of [
      'app/dist/assets',
      'packages/server/migrations',
      'packages/draw/fonts',
      'packages/draw/src/fonts',
      'packages/server/src/deploy',
    ])
      await mkdir(join(folder, part), { recursive: true })
    for (const file of [
      'app/dist/index.html',
      'app/dist/in-chat.html',
      'packages/draw/src/fonts/font-face.ts',
      'packages/draw/fonts/LICENCES.txt',
    ])
      await writeFile(join(folder, file), '')
    const deploy = join(folder, 'packages/server/src/deploy')
    await writeFile(join(deploy, 'worker-slot.ts'), "import './worker-service.ts'")
    await writeFile(
      join(deploy, 'worker-service.ts'),
      "export const task=new URL('./worker-process.ts',import.meta.url)",
    )
    for (const file of ['worker-process', 'unrelated'])
      await writeFile(join(deploy, file + '.ts'), 'export const value=1')
    const args = ['--no-env-file', '--no-install', 'packaging/packages.mjs']
    await run(process.execPath, args, { cwd: folder })
    const archive = join(folder, `packaging/dist/archives/office-server-${version}.tgz`)
    const files = (await run('tar', ['-tzf', archive])).stdout.split('\n')
    const config: unknown = parse(await readFile(join(folder, 'packaging/container/compose.yaml'), 'utf8'), {
      merge: true,
    })
    const worker = Schema.Struct({ command: Schema.Array(Schema.String) })
    const { services } = Schema.decodeUnknownSync(
      Schema.Struct({ services: Schema.Struct({ first: worker, second: worker }) }),
    )(config)
    for (const { command } of Object.values(services)) {
      const target = Schema.decodeUnknownSync(
        Schema.String.check(Schema.isPattern(/^node_modules\/@office\/server\/dist\/deploy\/[a-z-]+\.js$/)),
      )(command.at(-1))
      const path = target.replace('node_modules/@office/server/', 'package/')
      expect(files.includes(path)).toBe(true)
    }
    expect(files).toContain('package/dist/deploy/worker-service.js')
    expect(files).toContain('package/dist/deploy/worker-process.js')
    expect(files).not.toContain('package/dist/deploy/unrelated.js')
    const manifest = (await run('tar', ['-xOf', archive, 'package/package.json'])).stdout
    expect(
      Object.keys(
        Schema.decodeUnknownSync(Schema.Struct({ exports: Schema.Record(Schema.String, Schema.Unknown) }))(
          JSON.parse(manifest),
        ).exports,
      ).sort(),
    ).toEqual(['.', './package.json'])
    await rm(join(deploy, 'worker-slot.ts'))
    const missing = spawnSync(process.execPath, args, { cwd: folder, encoding: 'utf8' })
    expect(missing.status).toBe(1)
    expect(missing.stderr).toContain('worker-slot.js')
  } finally {
    await rm(folder, { recursive: true, force: true })
  }
}, 120_000)
