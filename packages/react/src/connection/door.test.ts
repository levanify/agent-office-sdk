import { createServer, type IncomingMessage, type ServerResponse } from 'node:http'
import { afterEach, expect, it, vi } from 'vitest'
import { connectionHeader, giving } from '@office/core'
import { Lifetime } from '@office/draw/editor'
import { Effect, Schema } from 'effect'
import { Calls } from './calls.ts'
import { webDoor, type Door } from './door.ts'
import { PersonPages } from './person-pages.ts'
import { Wire } from './wire.ts'
import { promised } from './page-runner.ts'

interface Came {
  readonly line: string
  readonly headers: IncomingMessage['headers']
  readonly body: string
}
let life = new Lifetime()
afterEach(() => {
  life.close()
  life = new Lifetime()
  vi.unstubAllGlobals()
})
async function server(answer: (came: Came, to: ServerResponse) => void) {
  const came: Came[] = [],
    http = createServer((asked, to) => {
      const parts: Uint8Array[] = []
      asked.on('data', (part: Uint8Array) => parts.push(part))
      asked.on('end', () => {
        const one = {
          line: `${asked.method} ${asked.url}`,
          headers: asked.headers,
          body: Buffer.concat(parts).toString(),
        }
        came.push(one)
        answer(one, to)
      })
    })
  await new Promise<void>((go) => http.listen(0, '127.0.0.1', go))
  life.until(() => {
    http.closeAllConnections()
    http.close()
  })
  const { port } = Schema.decodeUnknownSync(giving({ port: Schema.Int }))(http.address())
  vi.stubGlobal('window', { location: { href: 'http://localhost/' } })
  return { came, url: `http://127.0.0.1:${port}` }
}
const wireFor = (door: Door): Wire => new Wire(door, new Calls(door, life, () => undefined), Effect.succeed('t'))

it('P01 gives the key and the number of the line to its own server alone [cap:WORK-K1]', async () => {
  const ours = await server((_came, to) => to.end('{}')),
    theirs = await server((_came, to) => to.end('{}')),
    door = webDoor(`${ours.url}/`, () => 'key-1', true)
  await promised(door.ask({ method: 'POST', path: '/v1/edit', body: '{"a":1}', connection: 's:1' }))
  await promised(door.ask({ method: 'GET', path: '/v1/description', connection: 's:1' }))
  await promised(
    door.ask({ method: 'PUT', path: `${theirs.url}/put`, body: new Uint8Array([65]), type: 'a/b', connection: 's' }),
  )
  expect(ours.came.map(({ line, body }) => [line, body])).toEqual([
    ['POST /v1/edit', '{"a":1}'],
    ['GET /v1/description', ''],
  ])
  expect(ours.came.map(({ headers }) => [headers.authorization, headers[connectionHeader]])).toEqual([
    ['Bearer key-1', 's:1'],
    [undefined, undefined],
  ])
  expect(ours.came[0]?.headers['content-type']).toBe('application/json')
  expect(theirs.came.map(({ line, body }) => [line, body])).toEqual([['PUT /put', 'A']])
  expect(theirs.came[0]?.headers).toMatchObject({ 'content-type': 'a/b' })
  expect(theirs.came[0]?.headers.authorization).toBeUndefined()
  expect(theirs.came[0]?.headers[connectionHeader]).toBeUndefined()
})

it('E05 says that the server cannot be reached when the line is cut before the answer [cap:WORK-K1]', async () => {
  const { url } = await server((_came, to) => to.destroy())
  const asked = promised(webDoor(url, () => undefined, false).ask({ method: 'GET', path: '/v1/me' }))
  await expect(asked).rejects.toMatchObject({ reason: 'offline' })
})

it('G07 sends the same whole file again when the line is cut during the upload, and nothing twice after it arrived [cap:WORK-K1]', async () => {
  let cut = 2
  const { came, url } = await server(({ line }, to) => {
    if (line.startsWith('PUT') && cut-- > 0) to.destroy()
    else if (line === 'POST /v1/upload')
      to.end(
        JSON.stringify({
          uploadId: 'up_1',
          url: `${url}/put/1`,
          arrived: false,
          request: 'q_1',
          seen: 'q_1.1',
          generation: 'g1',
        }),
      )
    else to.end('')
  })
  const sent = await promised(
    wireFor(webDoor(url, () => undefined, false)).sendFile({
      name: 'Plan.xlsx',
      size: 3,
      bytes: () => Promise.resolve(new Uint8Array([65, 66, 67])),
    }),
  )
  expect(sent).toBe('up_1')
  expect(came.map(({ line, body }) => [line, line.startsWith('PUT') ? body : ''])).toEqual([
    ['POST /v1/upload', ''],
    ['PUT /put/1', 'ABC'],
    ['PUT /put/1', 'ABC'],
    ['PUT /put/1', 'ABC'],
  ])
})

it('T21 sends a file as the browser gives it to an application [cap:WORK-K1]', async () => {
  const { came, url } = await server(({ line }, to) => {
    if (line === 'POST /v1/upload')
      to.end(
        JSON.stringify({
          uploadId: 'up_1',
          url: `${url}/put/1`,
          arrived: false,
          request: 'q_1',
          seen: 'q_1.1',
          generation: 'g1',
        }),
      )
    else to.end('')
  })
  const file = new File(['ABC'], 'Plan.xlsx')
  expect(await promised(wireFor(webDoor(url, () => undefined, false)).sendFile(file))).toBe('up_1')
  expect(came.map(({ body }) => body).at(-1)).toBe('ABC')
})

it('E05 T21 asks again with the same change when the line is cut in the middle of the answer [cap:WORK-K1]', async () => {
  let cut = 1
  const { came, url } = await server((_came, to) => {
    const text = JSON.stringify({
      status: 'done',
      id: 'a_1',
      type: 'document',
      in: 'w_1',
      existed: false,
      request: 'q_1',
      seen: 'q_1.1',
      generation: 'g1',
    })
    to.writeHead(200, { 'content-length': String(text.length) })
    if (cut-- > 0) to.write(text.slice(0, 9), () => life.after(5, () => to.destroy()))
    else to.end(text)
  })
  const door = webDoor(url, () => undefined, false),
    calls = new Calls(door, life, () => undefined)
  expect((await promised(calls.act('create', { type: 'document', title: 'Plan' }))).id).toBe('a_1')
  expect(came).toHaveLength(2)
  expect(came[0]?.body).toContain('"changeId":"g1-')
  expect(came[1]?.body).toEqual(came[0]?.body)
})

it('T21 waits two minutes for an answer, stops the request then and says that it cannot tell whether it was done [cap:WORK-K1]', async () => {
  vi.useFakeTimers()
  try {
    const stopped: boolean[] = []
    vi.stubGlobal('window', { location: { href: 'http://localhost/' } })
    vi.stubGlobal(
      'fetch',
      (_address: string, { signal }: { readonly signal: AbortSignal }) =>
        new Promise<never>(() => {
          life.listen<AbortSignalEventMap, 'abort'>(signal, 'abort', () => {
            stopped.push(true)
          })
        }),
    )
    const door = webDoor('http://office.example', () => undefined, false)
    const asked = Promise.allSettled([promised(door.ask({ method: 'POST', path: '/v1/create', body: '{}' }))])
    await vi.advanceTimersByTimeAsync(119_999)
    expect(stopped).toEqual([])
    await vi.advanceTimersByTimeAsync(1)
    expect(stopped).toEqual([true])
    expect(await asked).toMatchObject([{ status: 'rejected', reason: { reason: 'no_answer' } }])
  } finally {
    vi.useRealTimers()
  }
})

it('E05 T21 makes a workspace once when the line is cut in the middle of the answer [cap:WORK-K1]', async () => {
  const { came, url } = await server(({ body }, to) => {
    if (body.includes('changeId')) {
      to.writeHead(400, { 'content-type': 'application/json' })
      to.end(JSON.stringify({ error: { refused: 'invalid', message: 'There is no "changeId" here' } }))
      return
    }
    to.writeHead(200, { 'content-length': '20' })
    to.write('{"id":', () => life.after(5, () => to.destroy()))
  })
  const door = webDoor(url, () => undefined, false),
    pages = new PersonPages(new Calls(door, life, () => undefined))
  await expect(promised(pages.makeWorkspace('Finance'))).rejects.toMatchObject({ reason: 'unexpected' })
  expect(came.map(({ body }) => body.includes('changeId'))).toEqual([true, false])
})

it('E05 T21 asks again for a workspace with the same changeId when the answer was cut [cap:WORK-K1]', async () => {
  const { came, url } = await server((_came, to) => {
    if (came.length === 1) {
      to.writeHead(200, { 'content-length': '20' })
      to.write('{"id":', () => life.after(5, () => to.destroy()))
      return
    }
    to.writeHead(200, { 'content-type': 'application/json' })
    to.end(JSON.stringify({ id: 'w_1' }))
  })
  const door = webDoor(url, () => undefined, false),
    pages = new PersonPages(new Calls(door, life, () => undefined))
  expect(await promised(pages.makeWorkspace('Finance'))).toBe('w_1')
  expect(came).toHaveLength(2)
  expect(came[0]?.body).toContain('"changeId":"g1-')
  expect(came[1]?.body).toEqual(came[0]?.body)
})
