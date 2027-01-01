import { execFile } from 'node:child_process'
import { cp, mkdir, mkdtemp, readFile, realpath, rm, symlink, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { promisify } from 'node:util'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { version } from './release-version.ts'

const root = fileURLToPath(new URL('../../../../', import.meta.url))
const names = ['core', 'ooxml', 'draw', 'sheet', 'deck', 'doc', 'server', 'react', 'pdf', 'office-addins']
const run = promisify(execFile)

async function workspace(folder: string): Promise<void> {
  await cp(join(root, 'packaging'), join(folder, 'packaging'), {
    recursive: true,
    filter: (path) => !path.endsWith('/dist'),
  })
  for (const path of ['tsconfig.base.json', 'effect.json', 'LICENSE']) await cp(join(root, path), join(folder, path))
  await symlink(join(root, 'node_modules'), join(folder, 'node_modules'))
  for (const path of [
    'app/dist/assets',
    'packages/draw/fonts',
    'packages/draw/src/fonts',
    'packages/server/migrations',
  ])
    await mkdir(join(folder, path), { recursive: true })
  await symlink(join(root, 'app/node_modules'), join(folder, 'app/node_modules'))
  await writeFile(join(folder, 'app/package.json'), JSON.stringify({ name: '@office/app', dependencies: {} }))
  for (const path of ['app/dist/index.html', 'app/dist/in-chat.html', 'packages/draw/src/fonts/font-face.ts'])
    await writeFile(join(folder, path), '')
  await writeFile(join(folder, 'packages/draw/fonts/LICENCES.txt'), 'Sample font notice')
  for (const name of names) {
    const at = join(folder, 'packages', name)
    await mkdir(join(at, 'src'), { recursive: true })
    await writeFile(join(at, 'src/public.ts'), 'export const value: number = 42\n')
    await writeFile(join(at, 'README.md'), name)
    await writeFile(
      join(at, 'package.json'),
      JSON.stringify({
        name: '@office/' + name,
        exports: { '.': './src/public.ts' },
        dependencies: {
          ...(name === 'pdf' ? { ws: '1.0.0' } : {}),
          ...(name === 'server'
            ? { '@agent-access/client': 'file:../../vendor/agent-access-client-0.1.0-abc.tgz' }
            : {}),
        },
      }),
    )
  }
  const pdfium = join(folder, 'packages/pdf/node_modules/@embedpdf/pdfium')
  await mkdir(pdfium, { recursive: true })
  await writeFile(join(pdfium, 'package.json'), JSON.stringify({ name: '@embedpdf/pdfium', types: './index.d.ts' }))
  await writeFile(join(pdfium, 'index.d.ts'), 'export interface WrappedPdfiumModule { readonly pages: number }\n')
  await mkdir(join(folder, 'packages/pdf/src/pdfium'))
  await writeFile(
    join(folder, 'packages/pdf/src/pdfium/engine.ts'),
    "import type { WrappedPdfiumModule } from '@embedpdf/pdfium'\nexport type Engine = WrappedPdfiumModule\n",
  )
  await writeFile(
    join(folder, 'packages/pdf/src/public.ts'),
    "export const value: number = 42\nexport type { Engine } from './pdfium/engine.ts'\n",
  )
  await mkdir(join(folder, 'vendor'))
  await writeFile(join(folder, 'vendor/agent-access-client-0.1.0-abc.tgz'), 'the client as it came')
  const client = join(folder, 'packages/server/node_modules/@agent-access/client')
  await mkdir(client, { recursive: true })
  await writeFile(
    join(client, 'package.json'),
    JSON.stringify({ name: '@agent-access/client', version: '0.1.0', license: 'MIT' }),
  )
  const dependency = join(folder, 'packages/pdf/node_modules/ws')
  await mkdir(dependency, { recursive: true })
  await writeFile(join(dependency, 'package.json'), JSON.stringify({ name: 'ws', version: '1.0.0', license: 'MIT' }))
  await writeFile(join(dependency, 'LICENSE'), 'Fixture library notice')
}

it('V01 packs every public module with declarations and dependency notices without an external package tool [cap:WORK-H4]', async () => {
  const folder = await realpath(await mkdtemp(join(tmpdir(), 'office-archives-')))
  try {
    await workspace(folder)
    const bin = join(folder, 'bin')
    await mkdir(bin)
    await symlink(process.execPath, join(bin, 'bun'))
    const env = { PATH: bin, TMPDIR: folder, HOME: folder }
    const build = Bun.spawn([process.execPath, '--no-env-file', '--no-install', 'packaging/packages.mjs'], {
      cwd: folder,
      env,
      stdout: 'pipe',
      stderr: 'pipe',
    })
    const [code, out, errors] = await Promise.all([
      build.exited,
      Bun.readableStreamToText(build.stdout),
      Bun.readableStreamToText(build.stderr),
    ])
    expect(errors.split('\n').filter((line) => /^(Error|error):|ENOENT/.test(line))).toEqual([])
    expect(code).toBe(0)
    expect(out.trim()).toBe(`Packed ${names.length} packages into packaging/dist/archives`)
    for (const name of names) {
      const archive = join(folder, 'packaging/dist/archives/office-' + name + `-${version}.tgz`)
      const entry = async (file: string): Promise<string> =>
        (await run('tar', ['-xOf', archive, 'package/' + file])).stdout
      const card = Schema.decodeUnknownSync(
        Schema.Struct({
          name: Schema.String,
          engines: Schema.Record(Schema.String, Schema.String),
          private: Schema.Boolean,
        }),
      )(JSON.parse(await entry('package.json')))
      expect(card).toEqual({ name: '@office/' + name, engines: { bun: '1.5.0' }, private: true })
      expect(await entry('dist/public.d.ts')).toContain('value: number')
      expect(await entry('dist/public.js')).toContain('42')
      expect(await entry('THIRD-PARTY-LICENCES.txt')).toContain('Fixture library notice')
      expect(await entry('LICENSE')).toBe(await readFile(join(root, 'LICENSE'), 'utf8'))
      if (name === 'pdf') expect(await entry('dist/pdfium/engine.d.ts')).not.toContain('@embedpdf')
      if (name === 'server')
        expect(
          Schema.decodeUnknownSync(Schema.Struct({ dependencies: Schema.Record(Schema.String, Schema.String) }))(
            JSON.parse(await entry('package.json')),
          ).dependencies,
        ).toMatchObject({ '@agent-access/client': '0.1.0' })
    }
    expect(await readFile(join(folder, 'packaging/dist/archives/agent-access-client-0.1.0.tgz'), 'utf8')).toBe(
      'the client as it came',
    )
  } finally {
    await rm(folder, { recursive: true, force: true })
  }
}, 120_000)
