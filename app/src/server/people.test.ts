import { mkdtemp, readFile, rm, stat } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { CannotStart } from '@office/server'
import { describe, expect, it } from 'vitest'
import { Effect, Result } from 'effect'
import type { Environment } from './environment.ts'
import { peopleHere as choosing } from './people.ts'

const peopleHere = async (environment: Environment, place: Parameters<typeof choosing>[1]) => {
  const people = await Effect.runPromise(choosing(environment, place))
  return (origin: string) => Effect.runPromise(people(projectAt(origin)))
}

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
        people = await (await peopleHere({}, { address, files }))(address),
        key = (await readFile(join(files, 'owner-key'), 'utf8')).trim()
      expect([people.kind, (await stat(join(files, 'owner-key'))).mode & 0o777]).toEqual(['me', 0o600])
      await peopleHere({}, { address, files })
      expect((await readFile(join(files, 'owner-key'), 'utf8')).trim()).toBe(key)
      const signsIn = (by: string) =>
        Effect.runPromise(
          people.handle(
            new Request(`${address}/access/signin`, {
              method: 'POST',
              headers: { origin: address },
              body: new URLSearchParams({ key: by }),
            }),
          ),
        )
      expect((await signsIn('guessed'))?.status).toBe(403)
      const cookie = (await signsIn(key))?.headers.get('set-cookie')?.split(';')[0] ?? '',
        who = await Effect.runPromise(people.who(new Request(address, { headers: { cookie } })))
      if (who === null) throw new Error('The key did not let its owner in')
      const { key: given } = await Effect.runPromise(people.connecting(who)),
        asks = (by: string) =>
          Effect.runPromise(
            Effect.result(people.agent(new Request(`${address}/mcp`, { headers: { authorization: `Bearer ${by}` } }))),
          )
      expect(Result.isSuccess(await asks(given ?? ''))).toBe(true)
      const refused = await asks('guessed')
      expect(Result.isFailure(refused) ? refused.failure : undefined).toMatchObject({
        _tag: 'Respond',
        response: { status: 401 },
      })
    }))
  it('P01 does not start for others before it is told who they are, and takes one answer only', () =>
    inFolder(async (files) => {
      const address = 'https://office.test',
        host = { HOST_APP_URL: 'https://app.test/', HOST_APP_SECRET: secret }
      await expect(peopleHere({}, { address, files })).rejects.toBeInstanceOf(CannotStart)
      expect((await (await peopleHere(host, { address, files }))(address)).kind).toBe('host')
      const both = await peopleHere({ ...host, OWNER_KEY: secret }, { address, files })
      await expect(both(address)).rejects.toBeInstanceOf(CannotStart)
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
    expect((await (await peopleHere({ OWNER_KEY: secret }, inBucket))(inBucket.address)).kind).toBe('me')
  })
})
