import { mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { filesInGuide } from '../../factory/customer/guide.ts'
import { npm } from './npm.ts'
import { version } from './release-version.ts'

it('T10 installs the full dependency graph declared by the embedding guide in an empty project [cap:WORK-H4]', async () => {
  const root = join(import.meta.dirname, '../../../..')
  const files = filesInGuide(await readFile(join(root, 'docs/guide/put-it-in-your-app.md'), 'utf8'))
  const manifest = files.find((file) => file.name === 'package.json')
  if (manifest === undefined) throw new Error('No customer package manifest')
  const pins = Schema.Record(Schema.String, Schema.String)
  const customer = Schema.decodeUnknownSync(Schema.Struct({ dependencies: pins, overrides: pins }))(
    JSON.parse(manifest.text),
  )
  const entryPoints = ['@office/react', '@office/server']
  const dependencies = Object.fromEntries(entryPoints.map((name) => [name, customer.dependencies[name]]))
  const required = new Set(entryPoints)
  const archives = new Map<string, string>()
  for (const name of required) {
    const source = join(root, 'packages', name.slice('@office/'.length), 'package.json')
    const workspace = Schema.decodeUnknownSync(
      Schema.Struct({ name: Schema.Literal(name), dependencies: Schema.optional(pins) }),
    )(JSON.parse(await readFile(source, 'utf8')))
    const indirect = new Set(Object.keys(workspace.dependencies ?? {}).filter((dep) => dep.startsWith('@office/')))
    for (const dep of indirect) required.add(dep)
    archives.set(
      name,
      JSON.stringify({
        name,
        version,
        dependencies: Object.fromEntries([...indirect].map((dep) => [dep, version])),
      }),
    )
  }
  expect(
    [...required]
      .filter(
        (name) =>
          !(entryPoints.includes(name) ? customer.dependencies : customer.overrides)[name]?.startsWith(
            'file:archives/',
          ),
      )
      .sort(),
  ).toEqual([])
  const folder = await mkdtemp(join(tmpdir(), 'office-guide-dependencies-'))
  try {
    const destination = join(folder, 'archives'),
      source = join(folder, 'source')
    await mkdir(destination)
    await mkdir(source)
    for (const text of archives.values()) {
      await writeFile(join(source, 'package.json'), text)
      await npm(folder, source, 'pack', '--pack-destination', destination)
    }
    await rm(source, { recursive: true })
    await writeFile(
      join(folder, 'package.json'),
      JSON.stringify({ private: true, dependencies, overrides: customer.overrides }),
    )
    await npm(folder, folder, 'install')
    for (const [name, text] of archives) {
      const installed = await readFile(join(folder, 'node_modules', name, 'package.json'), 'utf8')
      expect(Schema.decodeUnknownSync(Schema.Json)(JSON.parse(installed))).toEqual(
        Schema.decodeUnknownSync(Schema.Json)(JSON.parse(text)),
      )
    }
  } finally {
    await rm(folder, { recursive: true, force: true })
  }
}, 30_000)
