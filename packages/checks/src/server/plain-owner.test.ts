import { Client } from 'pg'
import { randomUUID } from 'node:crypto'
import { addressesOf, CannotStart, migrate } from '@office/server'
import { afterAll, beforeAll, expect, it } from 'vitest'
import { ownDatabase, type OwnDatabase } from '../../factory/closed/own-database.ts'
import { company, good, joins, saying, somePeople, startAt, type Place } from './test-office.ts'

let server: OwnDatabase
beforeAll(async () => {
  const its = await ownDatabase()
  if (its === undefined) throw new Error('This test needs the image postgres:16')
  server = its
}, 90_000)
afterAll(() => server.stop())

const asked = async (address: string, text: string): Promise<readonly unknown[]> => {
  const client = new Client(address)
  await client.connect()
  try {
    return (await client.query<object>(text)).rows
  } finally {
    await client.end()
  }
}
const passwordOf = (address: string): string => decodeURIComponent(new URL(address).password)
const beside = async (owner: string): Promise<string> => {
  const name = `more_${randomUUID().slice(0, 8)}`,
    at = new URL(owner)
  at.pathname = `/${name}`
  await asked(owner, `create database ${name}`)
  return at.href
}
const placeAt = (owner: string): Place => ({
  database: { owner, password: passwordOf(owner), ask: async () => [], drop: async () => undefined },
  folder: `/tmp/office-${randomUUID()}`,
  people: somePeople(),
  drop: async () => undefined,
})

it('V02 sets itself up with an owner who is no superuser and may not pass the rules on rows, in two databases at the same moment [cap:WORK-H1]', async () => {
  const other = await beside(server.owner)
  expect(
    await asked(
      server.owner,
      'select rolsuper, rolbypassrls, rolcreaterole from pg_roles where rolname = current_user',
    ),
  ).toEqual([{ rolsuper: false, rolbypassrls: false, rolcreaterole: true }])
  const [one, two] = await Promise.all([server.owner, other].map((its) => migrate(its, passwordOf(its))))
  expect(one?.length).toBeGreaterThan(40)
  expect(two).toEqual(one)
  await asked(server.owner, 'revoke office_rows from office_work; revoke office_gate from current_user')
  expect(await migrate(server.owner, passwordOf(server.owner))).toEqual([])
  expect(
    await asked(
      server.owner,
      "select pg_has_role('office_work', 'office_rows', 'usage') as rows, pg_has_role('office_gate', 'set') as gate, pg_has_role('office_door', 'office_rows', 'member') as door",
    ),
  ).toEqual([{ rows: true, gate: true, door: false }])
}, 120_000)

it('V02 works on that database, and one organisation finds nothing of another', async () => {
  const { office } = await startAt(placeAt(server.owner), {
    address: 'http://localhost:4100',
    port: 0,
    tell: () => undefined,
  })
  try {
    const [acme, other] = [await company(office, 'acme'), await company(office, 'other')],
      ben = await joins(office, acme, 'ben', 'viewer'),
      { id } = await acme.boss.do('create', { type: 'spreadsheet', title: 'Plan', in: acme.shared })
    expect(good(await ben.send('fetch', { id }))).toMatchObject({ id })
    expect(await other.boss.send('fetch', { id })).toMatchObject({ refused: 'not_found' })
  } finally {
    await office.close()
  }
}, 120_000)

it('V01 says which right is missing when another user made the accounts, and starts once that user has given it', async () => {
  const name = `second_${randomUUID().slice(0, 8)}`,
    owner = new URL(server.owner)
  await asked(server.owner, `create role ${name} login createdb createrole password 'only-for-tests'`)
  owner.username = name
  owner.password = 'only-for-tests'
  const own = await beside(owner.href),
    starts = () =>
      startAt(placeAt(own), {
        database: { owner: own, password: passwordOf(server.owner) },
        address: 'http://localhost:4100',
        port: 0,
        tell: () => undefined,
      })
  const refused = starts()
  await expect(refused).rejects.toBeInstanceOf(CannotStart)
  await expect(refused).rejects.toMatchObject({ message: saying('with admin option') })
  await asked(server.owner, `grant office_gate, office_rows to ${name} with admin option`)
  await (await starts()).office.close()
}, 120_000)

it('V02 keeps the branch that a hosted database wants behind each user, and listens beside the pooler', () => {
  const at = addressesOf(
    'postgres://office_owner.nk35mx@db.example.com:5432/office?sslmode=require',
    'p@ss',
    'postgres://office_owner.nk35mx%7Cbouncer@db.example.com:6432/office?sslmode=require',
  )
  expect(at).toEqual({
    app: 'postgres://office_app.nk35mx%7Cbouncer:p%40ss@db.example.com:6432/office?sslmode=require',
    door: 'postgres://office_door.nk35mx%7Cbouncer:p%40ss@db.example.com:6432/office?sslmode=require',
    work: 'postgres://office_work.nk35mx%7Cbouncer:p%40ss@db.example.com:6432/office?sslmode=require',
    news: 'postgres://office_work.nk35mx:p%40ss@db.example.com:5432/office?sslmode=require',
  })
})
