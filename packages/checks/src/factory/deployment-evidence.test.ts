import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { fingerprint } from '../../factory/expanded/catalog.ts'
import { snapshot } from '../../factory/expanded/verify.ts'
import { ourRepository } from './small-repository.ts'

it('M04 binds the shipped Dockerfiles, Compose and maintenance scripts to their real contents', async () => {
  const { files } = await snapshot(ourRepository)
  for (const name of ['Dockerfile', 'Dockerfile.tools', 'compose.yaml', 'backup.sh', 'restore.sh', 'start.sh']) {
    const path = 'packaging/container/' + name
    expect(files.get(path)).toBe(fingerprint(await readFile(join(ourRepository, path), 'utf8')))
  }
  expect([...files.keys()].some((path) => path.startsWith('packaging/dist/'))).toBe(false)
}, 120_000)
