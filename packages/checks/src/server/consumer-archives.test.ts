import { execFile } from 'node:child_process'
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { dirname, join } from 'node:path'
import { promisify } from 'node:util'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { version } from './release-version.ts'

it('C09 resolves indirect SDK archives from the guide in a standalone Bun project [cap:WORK-H4]', async () => {
  const guide = await readFile(new URL('../../../../docs/guide/put-it-in-your-app.md', import.meta.url), 'utf8')
  const manifest = guide.split('Save this as `package.json`:\n\n```json\n')[1]?.split('\n```')[0]
  if (manifest === undefined) throw new Error('Missing customer manifest')
  const folder = await mkdtemp(join(tmpdir(), 'office-manifest-'))
  try {
    await writeFile(join(folder, 'package.json'), manifest)
    const projectValue = async (name: string) => {
      const { stdout } = await promisify(execFile)(process.execPath, ['pm', 'pkg', 'get', name], {
        cwd: folder,
        env: { HOME: folder, PATH: dirname(process.execPath) },
      })
      return Schema.decodeUnknownSync(Schema.Record(Schema.String, Schema.String))(JSON.parse(stdout))
    }
    const dependencies = await projectValue('dependencies'),
      overrides = await projectValue('overrides')
    for (const name of ['react', 'server'])
      expect(dependencies['@office/' + name]).toBe('file:archives/office-' + name + `-${version}.tgz`)
    for (const name of ['core', 'ooxml', 'draw', 'sheet', 'deck', 'doc'])
      expect(overrides['@office/' + name]).toBe('file:archives/office-' + name + `-${version}.tgz`)
    expect(await projectValue('engines')).toEqual({ bun: '1.5.0' })
  } finally {
    await rm(folder, { recursive: true, force: true })
  }
})
