import { execFile } from 'node:child_process'
import { randomUUID } from 'node:crypto'
import { mkdir, mkdtemp, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { promisify } from 'node:util'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { mustBeOwn, type OwnDatabase } from '@office/server'
import { saying } from './test-office.ts'

const docker = async (...args: readonly string[]): Promise<string> => (await promisify(execFile)('docker', [...args])).stdout.trim()
describe('two copies of the product on one computer', () => {
  const name = `office-two-copies-${randomUUID().slice(0, 8)}`
  let first = '', second = '', container = ''
  const its = (folder: string, own = name): OwnDatabase => ({ folder, container: own, volume: own })
  beforeAll(async () => {
    [first = '', second = ''] = await Promise.all(['first', 'second'].map((which) => mkdtemp(join(tmpdir(), `${which}-`))))
    container = await docker('create', '--pull', 'never', '--name', name, '--label', `com.docker.compose.project.working_dir=${first}`, 'postgres:16')
    await docker('volume', 'create', name)
  }, 60_000)
  afterAll(async () => {
    await docker('rm', '--force', '--volumes', container)
    await docker('volume', 'rm', name)
    await Promise.all([first, second].map((folder) => rm(folder, { recursive: true, force: true })))
  })
  it('V01 never takes over the database of another copy, and says where that is', async () => {
    await expect(mustBeOwn(its(second))).rejects.toMatchObject({ message: saying(first) })
    expect(await docker('ps', '--all', '--no-trunc', '--quiet', '--filter', `name=^/?${name}$`)).toBe(container)
  }, 60_000)
  it('V01 starts again with its own database, also after its folder was written with another ending', async () => {
    await mkdir(join(first, '.local'))
    await writeFile(join(first, '.local', 'database-password'), 'made up for this test')
    await expect(mustBeOwn(its(first))).resolves.toBeUndefined()
    await expect(mustBeOwn(its(`${first}/`))).resolves.toBeUndefined()
  }, 60_000)
  it('V01 does not begin on data of which it has no password', async () => {
    await expect(mustBeOwn({ folder: second, container: `${name}-none`, volume: name })).rejects.toMatchObject({ message: saying(name) })
    await expect(mustBeOwn({ folder: second, container: `${name}-none`, volume: `${name}-none` })).resolves.toBeUndefined()
  }, 60_000)
})
