import { describe, expect, it } from 'vitest'
import { Database, NotConnected } from './connection.ts'

describe('a database that gives no connection', () => {
  it('V04 says that nothing was begun, so that the same can be sent again', async () => {
    const nowhere = 'postgres://nobody@127.0.0.1:1/nothing', database = new Database({ app: nowhere, door: nowhere, work: nowhere }, () => undefined, { all: 2, each: [] })
    await expect(database.as('key', () => Promise.resolve(1))).rejects.toBeInstanceOf(NotConnected)
    await database.close()
  })
})
