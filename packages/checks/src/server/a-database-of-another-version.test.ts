import { execFile } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import { CannotStart } from '@office/server'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { startAt, makePlace, saying, type Place } from './test-office.ts'

const serve = fileURLToPath(new URL('../../../../app/src/server/serve.ts', import.meta.url)),
  changed = '021-plans.sql',
  last = '028-who-closed-it.sql'

describe('a database that another state of the program has made', () => {
  let place: Place
  beforeAll(async () => {
    place = await makePlace()
  }, 120_000)
  afterAll(async () => {
    await place.drop()
  })
  const starts = () => startAt(place, { address: 'http://localhost:1', port: 0, server: 'test' })
  const done = async (): Promise<unknown> =>
    (await place.database.ask('select count(*)::int as n from migration'))[0]?.['n']

  it('V05 is not touched, and the program says in plain words which step differs, without where in the code that was', async () => {
    const before = await done(),
      [kept] = await place.database.ask('select print from migration where name = $1', [changed])
    await place.database.ask("update migration set print = 'of this morning' where name = $1", [changed])
    await place.database.ask('delete from migration where name = $1', [last])
    const owner = new URL(place.database.owner)
    owner.password = ''
    const { code, text } = await new Promise<{ readonly code: unknown; readonly text: string }>((go) => {
      execFile(
        process.execPath,
        [serve],
        {
          env: {
            PATH: process.env['PATH'],
            OFFICE_DATABASE: owner.toString(),
            OFFICE_DATABASE_PASSWORD: place.database.password,
            OFFICE_FILES: place.folder,
            OFFICE_ADDRESS: 'http://localhost:1',
            OFFICE_PORT: '1',
          },
        },
        (error, _out, err) => {
          go({ code: error?.code, text: err })
        },
      )
    })
    expect([code, text]).toEqual([1, saying(changed)])
    expect(text).not.toMatch(/^ +at /m)
    expect(await done()).toBe(Number(before) - 1)
    await place.database.ask('update migration set print = $2 where name = $1', [changed, kept?.['print']])
  }, 60_000)
  it('V05 names the step that does not fit when the database has it already under another name', async () => {
    await expect(starts()).rejects.toBeInstanceOf(CannotStart)
    await expect(starts()).rejects.toMatchObject({ cause: { migration: last } })
  }, 60_000)
})
