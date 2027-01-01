import { create } from 'tar'
import { execFile } from 'node:child_process'
import { cp, mkdir, mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { promisify } from 'node:util'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { byDefault } from '@office/core'
import { filesInGuide } from '../../factory/customer/guide.ts'
import { version } from './release-version.ts'

const root = join(import.meta.dirname, '../../../..')
const pins = Schema.Record(Schema.String, Schema.String)
const card = Schema.Struct({ dependencies: byDefault(pins, {}) })
const notOnNpm = /^@(?:office|agent-access|agent-kit)\//

describe('Installs from our packed archives', () => {
  let out = ''
  const wanted = new Map<string, readonly string[]>()
  beforeAll(async () => {
    out = await mkdtemp(join(tmpdir(), 'office-packed-installs-'))
    await mkdir(join(out, 'archives'))
    for (const name of await readdir(join(root, 'packages'))) {
      if (name === 'checks') continue
      const source = Schema.decodeUnknownSync(card)(
        JSON.parse(await readFile(join(root, 'packages', name, 'package.json'), 'utf8')),
      )
      const dependencies: Record<string, string> = {}
      for (const [dependency, pin] of Object.entries(source.dependencies)) {
        const [, file, archive, its] = /^file:\.\.\/\.\.\/(vendor\/([a-z-]+-(\d+\.\d+\.\d+)).*\.tgz)$/.exec(pin) ?? []
        if (file !== undefined && archive !== undefined)
          await cp(join(root, file), join(out, 'archives', `${archive}.tgz`))
        dependencies[dependency] = its ?? (pin === 'workspace:*' ? version : pin)
      }
      const text = JSON.stringify({ name: `@office/${name}`, version, dependencies })
      await mkdir(join(out, 'packages', name), { recursive: true })
      await writeFile(join(out, 'packages', name, 'package.json'), text)
      await create(
        {
          file: join(out, 'archives', `office-${name}-${version}.tgz`),
          cwd: join(out, 'packages', name),
          prefix: 'package',
          gzip: true,
        },
        ['package.json'],
      )
      wanted.set(
        `@office/${name}`,
        Object.keys(dependencies).filter((dependency) => notOnNpm.test(dependency)),
      )
    }
  })
  afterAll(async () => {
    await rm(out, { recursive: true, force: true })
  })

  async function lacks(start: string, overrides: Readonly<Record<string, string>>, at: string) {
    const archives = await readdir(join(at, 'archives'))
    const needed = new Set(wanted.get(start))
    for (const name of needed) for (const dependency of wanted.get(name) ?? []) needed.add(dependency)
    expect(needed).toContain('@agent-kit/product')
    return [...needed].filter((name) => !archives.some((file) => overrides[name] === `file:archives/${file}`))
  }

  it('V01 gives the server image an archive for every package that npm does not have [cap:WORK-H4]', async () => {
    const stage = join(out, 'image')
    await mkdir(stage)
    const script = `import { serverArchives } from './packaging/image-archives.ts'
      console.log(JSON.stringify(await serverArchives(...${JSON.stringify([out, stage, version])})))`
    const { stdout } = await promisify(execFile)(process.execPath, ['--no-env-file', '--no-install', '-e', script], {
      cwd: root,
    })
    const { overrides } = Schema.decodeUnknownSync(Schema.Struct({ overrides: pins }))(JSON.parse(stdout))
    expect(await lacks('@office/server', overrides, stage)).toEqual([])
  })

  it('T10 gives the project of the guide an archive for every package that npm does not have [cap:WORK-H4]', async () => {
    const guide = filesInGuide(await readFile(join(root, 'docs/guide/put-it-in-your-app.md'), 'utf8'))
    const manifest = guide.find((file) => file.name === 'package.json')
    if (manifest === undefined) throw new Error('No customer package manifest')
    const { overrides } = Schema.decodeUnknownSync(Schema.Struct({ overrides: pins }))(JSON.parse(manifest.text))
    expect(await lacks('@office/server', overrides, out)).toEqual([])
    expect(await lacks('@office/react', overrides, out)).toEqual([])
  })
})
