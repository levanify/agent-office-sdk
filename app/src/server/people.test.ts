import { mkdtemp, readFile, rm, stat } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { CannotStart } from '@office/server'
import { describe, expect, it } from 'vitest'
import { peopleHere } from './people.ts'

const secret = 'a secret for tests that is long enough'
const projectAt = (origin: string) => ({ origin, resource: `${origin}/mcp`, scopes: ['read', 'write'] as const })
async function inFolder(go: (files: string) => Promise<void>): Promise<void> {
  const folder = await mkdtemp(join(tmpdir(), 'office-people-'))
  try {
    await go(join(folder, 'files'))
  } finally {
    await rm(folder, { recursive: true, force: true })
  }
}

describe('who the people of a server are', () => {
  it('P01 makes one owner key on this computer, keeps it for its owner alone, and lets in who has it', () =>
    inFolder(async (files) => {
      const address = 'http://localhost:4100',
        people = (await peopleHere({}, { address, files }))(projectAt(address)),
        key = (await readFile(join(files, 'owner-key'), 'utf8')).trim()
      expect([people.kind, (await stat(join(files, 'owner-key'))).mode & 0o777]).toEqual(['me', 0o600])
      await peopleHere({}, { address, files })
      expect((await readFile(join(files, 'owner-key'), 'utf8')).trim()).toBe(key)
      const signsIn = (by: string) =>
        people.handle(
          new Request(`${address}/access/signin`, {
            method: 'POST',
            headers: { origin: address },
            body: new URLSearchParams({ key: by }),
          }),
        )
      expect((await signsIn('guessed'))?.status).toBe(403)
      const cookie = (await signsIn(key))?.headers.get('set-cookie')?.split(';')[0] ?? '',
        who = await people.who(new Request(address, { headers: { cookie } }))
      if (who === null) throw new Error('The key did not let its owner in')
      const { key: given } = await people.connecting(who),
        asks = (by: string) =>
          people.agent(new Request(`${address}/mcp`, { headers: { authorization: `Bearer ${by}` } }))
      expect(await asks(given ?? '')).not.toBeInstanceOf(Response)
      expect(await asks('guessed')).toBeInstanceOf(Response)
    }))
  it('P01 does not start for others before it is told who they are, and takes one answer only', () =>
    inFolder(async (files) => {
      const address = 'https://office.test',
        host = { HOST_APP_URL: 'https://app.test/', HOST_APP_SECRET: secret }
      await expect(peopleHere({}, { address, files })).rejects.toBeInstanceOf(CannotStart)
      expect((await peopleHere(host, { address, files }))(projectAt(address)).kind).toBe('host')
      const both = await peopleHere({ ...host, OWNER_KEY: secret }, { address, files })
      expect(() => both(projectAt(address))).toThrow()
    }))
  it('P01 makes no owner key when the files are in a bucket, and takes the one it is given [cap:WORK-H1]', async () => {
    const inBucket = {
      address: 'http://localhost:4100',
      files: {
        bucket: 'office',
        endpoint: 'http://127.0.0.1:1',
        region: 'auto',
        accessKeyId: 'a',
        secretAccessKey: 'b',
      },
    }
    await expect(peopleHere({}, inBucket)).rejects.toBeInstanceOf(CannotStart)
    expect((await peopleHere({ OWNER_KEY: secret }, inBucket))(projectAt(inBucket.address)).kind).toBe('me')
  })
})
