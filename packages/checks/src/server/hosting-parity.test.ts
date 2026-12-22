import { Database } from 'bun:sqlite'
import { randomUUID } from 'node:crypto'
import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { loadFonts, shelfContext } from '@office/draw'
import { filesOnDisk, spreadsheets, type FileStore, type Office, type ServerOptions } from '@office/server'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { Browser } from './browser.ts'
import { overMcp } from './over-mcp.ts'
import { SignInService } from './sign-in-service.ts'
import {
  agentOf,
  company,
  good,
  idIn,
  makePlace,
  numberIn,
  openOffice,
  type Caller,
  type Place,
} from './test-office.ts'

type Setup = 'folder' | 'customer' | 'hosted analogue'
interface Storage {
  readonly files: string | FileStore
  readonly inspect: FileStore
  readonly close: () => Promise<void>
}
const blob = (organization: string, name: string) => [organization, name, randomUUID()].join('/')
function objects(db: Database): FileStore {
  db.run(
    'create table if not exists objects (tenant text, path text, bytes blob, written integer, primary key (tenant, path))',
  )
  const putAt: FileStore['putAt'] = async (tenant, path, bytes) => {
    db.run('insert or replace into objects values (?, ?, ?, ?)', [tenant, path, bytes, Date.now()])
  }
  return {
    put: async (tenant, name, bytes) => {
      const path = blob(tenant, name)
      await putAt(tenant, path, bytes)
      return path
    },
    putAt,
    get: async (tenant, path) => {
      const row = db
        .query<{ readonly bytes: Uint8Array }, [string, string]>(
          'select bytes from objects where tenant = ? and path = ?',
        )
        .get(tenant, path)
      if (row === null) throw new Error('No object')
      return new Uint8Array(row.bytes)
    },
    writtenBefore: async function* (tenant, moment) {
      const found = db.query<{ readonly path: string }, [string, number]>(
        'select path from objects where tenant = ? and written < ?',
      )
      for (const row of found.all(tenant, moment.getTime())) yield row.path
    },
    remove: async (tenant, path) => {
      db.run('delete from objects where tenant = ? and path = ?', [tenant, path])
    },
    removeAll: async (tenant) => {
      db.run('delete from objects where tenant = ?', [tenant])
    },
  }
}

function objectService(inspect: FileStore) {
  const service = Bun.serve({
    hostname: '127.0.0.1',
    port: 0,
    async fetch(request) {
      const params = new URL(request.url).searchParams
      const tenant = params.get('tenant') ?? ''
      const path = params.get('path')
      if (request.method === 'DELETE') {
        if (path === null) await inspect.removeAll(tenant)
        else await inspect.remove(tenant, path)
      } else if (path === null)
        return Response.json(
          await Array.fromAsync(inspect.writtenBefore(tenant, new Date(Number(params.get('before'))))),
        )
      else if (request.method === 'PUT') await inspect.putAt(tenant, path, new Uint8Array(await request.arrayBuffer()))
      else return new Response(new Uint8Array(await inspect.get(tenant, path)))
      return new Response(null, { status: 204 })
    },
  })
  const call = async (params: Record<string, string>, method = 'GET', bytes?: Uint8Array) => {
    const reply = await fetch(new URL('?' + new URLSearchParams(params).toString(), service.url), {
      method,
      ...(bytes === undefined ? {} : { body: new Uint8Array(bytes) }),
    })
    if (!reply.ok) throw new Error('Object service returned ' + reply.status)
    return reply
  }
  const putAt: FileStore['putAt'] = async (tenant, path, bytes) => {
    await call({ tenant, path }, 'PUT', bytes)
  }
  const files: FileStore = {
    put: async (tenant, name, bytes) => {
      const path = blob(tenant, name)
      await putAt(tenant, path, bytes)
      return path
    },
    putAt,
    get: async (tenant, path) => new Uint8Array(await (await call({ tenant, path })).arrayBuffer()),
    writtenBefore: async function* (tenant, moment) {
      const response = await call({ tenant, before: String(moment.getTime()) })
      yield* z.array(z.string()).parse(await response.json())
    },
    remove: async (tenant, path) => {
      await call({ tenant, path }, 'DELETE')
    },
    removeAll: async (tenant) => {
      await call({ tenant }, 'DELETE')
    },
  }
  return { files, stop: () => service.stop(true) }
}

function storage(place: Place, setup: Setup): Storage {
  if (setup === 'folder') return { files: place.folder, inspect: filesOnDisk(place.folder), close: async () => {} }
  const db = new Database(join(place.folder, 'objects.sqlite'))
  const inspect = objects(db)
  const service = setup === 'customer' ? undefined : objectService(inspect)
  return {
    files: service?.files ?? inspect,
    inspect,
    close: async () => {
      await service?.stop()
      db.close()
    },
  }
}

const later = () => new Date(Date.now() + 60_000)
async function verifyStore(backend: Storage) {
  const store = typeof backend.files === 'string' ? backend.inspect : backend.files
  const bytes = new Uint8Array([0, 127, 255])
  const path = await store.put('first', 'sample', bytes)
  const other = await store.put('second', 'sample', bytes)
  expect(await store.get('first', path)).toEqual(bytes)
  expect(await Array.fromAsync(store.writtenBefore('first', new Date(0)))).toEqual([])
  expect(await Array.fromAsync(store.writtenBefore('first', later()))).toEqual([path])
  await store.remove('first', path)
  expect(await Array.fromAsync(backend.inspect.writtenBefore('first', later()))).toEqual([])
  await store.putAt('first', path, bytes)
  expect(await backend.inspect.get('first', path)).toEqual(bytes)
  await store.removeAll('first')
  expect(await Array.fromAsync(backend.inspect.writtenBefore('first', later()))).toEqual([])
  expect(await store.get('second', other)).toEqual(bytes)
  await store.removeAll('second')
}

const email = 'writer@company.test'
const record = z.record(z.string(), z.unknown())
async function enter(origin: string, service: SignInService | undefined, invite?: string) {
  const web = new Browser(origin)
  if (service === undefined) {
    const local = { email, password: 'synthetic test only' }
    const start =
      invite === undefined
        ? await web.post('/sign-in', local)
        : await web.post('/sign-in/new', { ...local, key: invite, name: 'Writer' })
    const { arrival, organisations } = z
      .object({ arrival: z.string(), organisations: z.array(z.object({ id: z.string() })) })
      .parse(start.json)
    expect((await web.post('/sign-in/organisation', { arrival, organisation: organisations[0]?.id })).status).toBe(200)
  } else {
    service.isUsedBy({ sub: 'writer', email, email_verified: true, name: 'Writer' })
    const begun = await web.get('/sign-in/with/company' + (invite === undefined ? '' : '?invite=' + invite))
    const redirect = new URL(begun.headers.get('location') ?? '')
    expect(redirect.origin).toBe(service.issuer)
    const there = await fetch(redirect, { redirect: 'manual' })
    const back = new URL(there.headers.get('location') ?? '')
    expect(back.origin).toBe(origin)
    expect((await web.get(back.href)).status).toBe(303)
  }
  expect((await web.get('/v1/me')).json).toMatchObject({ person: { name: 'Writer' }, organisation: { name: 'Parity' } })
  return web
}

async function send(web: Browser, action: string, input: Readonly<Record<string, unknown>>) {
  const answer = await web.post('/v1/' + action, input)
  expect(answer.status).toBe(200)
  return record.parse(answer.json)
}

const numbers = z.array(z.array(z.object({ value: z.number() })))
const values = (cells: unknown) => numbers.parse(cells)[0]?.map((cell) => cell.value)
const range = 'Sheet1!A1:B1'
async function write(web: Browser, id: string, amount: number) {
  const read = await send(web, 'fetch', { id, what: 'outline' })
  const input = {
    id,
    changeId: 'g1-' + randomUUID(),
    baseRevision: numberIn(read),
    request: idIn(read, 'request'),
    seen: [idIn(read, 'seen')],
    edits: [{ edit: 'setCells', at: 'Sheet1!A1', values: [[amount, '=A1*3']] }],
  }
  const edited = await send(web, 'edit', input)
  expect(await send(web, 'edit', input)).toMatchObject({
    status: 'done',
    change: edited['change'],
    revision: edited['revision'],
  })
  return idIn(edited, 'change')
}

async function create(web: Browser, office: Office, origin: string, boss: Caller) {
  const viewer = overMcp(await agentOf(boss), origin)
  const id = idIn(await send(web, 'create', { type: 'spreadsheet', title: 'Forecast', changeId: 'g1-create' }))
  await write(web, id, 7)
  const change = await write(web, id, 9)
  await send(web, 'undo', { of: [change], changeId: 'g1-undo' })
  const to = good(await office.settings.me(boss.key)).person.id
  const asked = await send(web, 'share', { id, change: { kind: 'give', role: 'viewer', to }, changeId: 'g1-give' })
  expect(asked).toMatchObject({ status: 'waiting_for_approval' })
  expect(await viewer.send('fetch', { id })).toMatchObject({ refused: 'not_found' })
  const approval = idIn(asked, 'approvalUrl').split('/').at(-1)
  await send(web, 'decide', {
    id: approval,
    decisions: [{ item: approval, choice: 'approve' }],
    changeId: 'g1-approve',
  })
  expect(values((await viewer.read(id, { place: range }))['cells'])).toEqual([7, 21])
  expect(await viewer.tryEdit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[4]] }])).toMatchObject({
    refused: 'not_allowed',
  })
  return id
}

async function reopen(web: Browser, id: string) {
  const read = await send(web, 'fetch', { id, what: 'content', place: range })
  const file = await send(web, 'download', { id, format: 'office' })
  const address = new URL(idIn(file, 'url'))
  expect(address.origin).toBe(web.origin)
  const response = await fetch(address)
  expect(response.status).toBe(200)
  const book = good(
    workbooks.importOffice(new Uint8Array(await response.arrayBuffer()), 'Forecast.xlsx', { context: shelfContext }),
  )
  try {
    const reopened = good(good(book.range(range)).read())
    return { revision: numberIn(read), values: values(read['cells']), xlsx: values(reopened.cells) }
  } finally {
    book.dispose()
  }
}

async function exercise(setup: Setup, sheet: ReturnType<typeof spreadsheets>) {
  const place = await makePlace()
  const service = setup === 'folder' ? undefined : new SignInService()
  let backend = storage(place, setup)
  let office = openOffice(place)
  try {
    const [database] = await place.database.ask('select current_database() as name')
    const name = z.string().parse(database?.['name'])
    await verifyStore(backend)
    const { port } = await office.listen({ port: 0 })
    await office.close()
    await service?.start()
    const origin = 'http://127.0.0.1:' + port
    const start = async () => {
      const options: Partial<ServerOptions> = {
        origin,
        types: [sheet],
        files: backend.files,
        signInWith:
          service === undefined
            ? []
            : [{ name: 'company', title: 'Company', issuer: service.issuer, client: 'office' }],
        ...(setup === 'hosted analogue'
          ? { plans: { trial: { name: 'Trial', days: 14, files: 10, people: 10, agentWork: 100, requests: null } } }
          : {}),
      }
      office = openOffice(place, options)
      await office.listen({ port })
    }
    await start()
    const team = await company(office, 'Parity')
    const invitation = good(await office.settings.invite(team.boss.key, email, false))
    const web = await enter(origin, service, invitation.key)
    if (setup === 'hosted analogue') {
      expect((await web.get('/v1/organisation')).json).toMatchObject({ error: { refused: 'not_allowed' } })
      const admin = new Browser(origin)
      expect((await admin.get('/v1/organisation', { authorization: 'Bearer ' + team.boss.key })).json).toMatchObject({
        plan: 'Trial',
      })
    }
    const id = await create(web, office, origin, team.boss)
    await office.close()
    await backend.close()
    backend = storage(place, setup)
    const stored = await Array.fromAsync(backend.inspect.writtenBefore(team.id, later()))
    expect(stored.some((path) => path.startsWith(team.id + '/' + id + '/'))).toBe(true)
    await start()
    return { name, result: await reopen(await enter(origin, service), id) }
  } finally {
    await office.close()
    await backend.close()
    await service?.stop()
    await place.drop()
  }
}

it('V02 preserves workbook edits and viewer access under local, customer and simulated hosted trial policies [cap:WORK-H1]', async () => {
  const fonts = await loadFonts((file) => readFile(new URL(file, new URL('../../../draw/fonts/', import.meta.url))))
  const sheet = spreadsheets(fonts)
  const expected = { revision: 3, values: [7, 21], xlsx: [7, 21] }
  const local = await exercise('folder', sheet)
  expect(local.result).toEqual(expected)
  const customer = await exercise('customer', sheet)
  expect(customer.result).toEqual(local.result)
  const hosted = await exercise('hosted analogue', sheet)
  expect(hosted.result).toEqual(local.result)
  expect(new Set([local.name, customer.name, hosted.name]).size).toBe(3)
}, 120_000)

it('V02 requires all six file store operations at startup [cap:WORK-H1]', async () => {
  const place = await makePlace()
  let office: Office | undefined
  try {
    for (const method of ['put', 'putAt', 'get', 'writtenBefore', 'remove', 'removeAll']) {
      const files = filesOnDisk(place.folder)
      Reflect.deleteProperty(files, method)
      expect(() => {
        office = openOffice(place, { files })
      }).toThrow(TypeError)
    }
  } finally {
    await office?.close()
    await place.drop()
  }
}, 60_000)
