import { Effect } from 'effect'
import { NotConnected } from './trouble.ts'
import { describe, expect, it } from 'vitest'
import { Database, type Visitor } from './connection.ts'

describe('a database that gives no connection', () => {
  it('V04 says that nothing was begun, so that the same can be sent again', async () => {
    const visit = (): Effect.Effect<Visitor> =>
      Effect.succeed({
        organisation: { id: 'org', name: 'One' },
        belongs: true,
        person: { id: 'usr', name: 'Ann' },
        own: 'member:org:usr',
        principals: ['member:org:usr'],
        app: 'web',
        appName: 'Agent Office',
        kind: 'web',
        onlyReads: false,
        administrator: false,
      })
    const nowhere = 'postgres://nobody@127.0.0.1:1/nothing',
      database = new Database(
        { app: nowhere, door: nowhere, work: nowhere },
        () => undefined,
        { all: 2, each: [] },
        { of: visit, behind: visit, begins: () => Effect.void },
      )
    await expect(Effect.runPromise(database.as('key', () => Effect.succeed(1)))).rejects.toBeInstanceOf(NotConnected)
    await Effect.runPromise(database.close())
  })
})
