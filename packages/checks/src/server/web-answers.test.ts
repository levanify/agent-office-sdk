import { once } from 'node:events'
import { connect } from 'node:net'
import { afterAll, beforeAll, expect, it } from 'vitest'
import { makePlace, openOffice, type Place } from './test-office.ts'

const part = new Uint8Array(1_048_576)
const asked = Promise.withResolvers<AbortSignal>(),
  more = Promise.withResolvers<undefined>()
let place: Place, office: ReturnType<typeof openOffice>, port: number
beforeAll(async () => {
  place = await makePlace()
  office = openOffice(place, {
    morePages: [
      {
        method: 'POST',
        path: '/size',
        answer: async (request) => new Response(String((await request.bytes()).length)),
      },
      {
        method: 'GET',
        path: '/slow',
        answer: () =>
          new Response(
            new ReadableStream({
              async pull(to) {
                await more.promise
                to.enqueue(new TextEncoder().encode('late'))
                to.close()
              },
            }),
          ),
      },
      {
        method: 'GET',
        path: '/waits',
        answer: (request) => {
          asked.resolve(request.signal)
          return new Response(
            new ReadableStream({
              start: (to) => {
                to.enqueue(part.slice(0, 1))
              },
            }),
          )
        },
      },
      {
        method: 'GET',
        path: '/cookies',
        answer: () =>
          new Response('two', {
            headers: [
              ['set-cookie', 'a=1'],
              ['set-cookie', 'b=2'],
            ],
          }),
      },
    ],
  })
  port = (await office.listen({ port: 0 })).port
}, 60_000)
afterAll(async () => {
  await office.close()
  await place.drop()
})
const ask = (path: string, init: RequestInit = {}): Promise<Response> => fetch(`http://127.0.0.1:${port}${path}`, init)
const says = async (text: string): Promise<string> => {
  const line = connect(port, '127.0.0.1')
  let heard = ''
  line.setEncoding('utf8').on('data', (more: string) => {
    heard += more
  })
  line.write(text)
  await once(line, 'close')
  return heard
}

it('V01 sends the headers of an answer before its first part is ready, and keeps every cookie [cap:WORK-H4]', async () => {
  const slow = await ask('/slow')
  expect(slow.status).toBe(200)
  more.resolve(undefined)
  expect(await slow.text()).toBe('late')
  const both = await ask('/cookies')
  expect(both.headers.getSetCookie()).toEqual(['a=1', 'b=2'])
  expect(both.headers.get('content-length')).toBe('3')
})

it('V01 tells an answer that nobody waits for it any more [cap:WORK-H4]', async () => {
  const leaving = new AbortController(),
    waits = await ask('/waits', { signal: leaving.signal })
  expect(waits.status).toBe(200)
  const signal = await asked.promise
  expect(signal.aborted).toBe(false)
  const gone = once(signal, 'abort')
  leaving.abort()
  await gone
  expect(signal.aborted).toBe(true)
})

it('V01 refuses an upload over the limit, also when it does not say how large it is [cap:WORK-H4]', async () => {
  const named = await says(
    'POST /size HTTP/1.1\r\nhost: localhost\r\nconnection: close\r\ncontent-length: 104857601\r\n\r\n',
  )
  expect(named).toMatch(/^HTTP\/1\.1 413 /)
  const line = connect(port, '127.0.0.1')
  await once(line, 'connect')
  const answered = once(line, 'data')
  line.on('error', () => undefined)
  line.write('POST /size HTTP/1.1\r\nhost: localhost\r\ntransfer-encoding: chunked\r\n\r\n')
  for (let sent = 0; sent < 101; sent++) {
    line.write('100000\r\n')
    line.write(part)
    line.write('\r\n')
  }
  expect(String((await answered)[0])).toMatch(/^HTTP\/1\.1 413 /)
  line.destroy()
  const fits = await ask('/size', { method: 'POST', body: part })
  expect(await fits.text()).toBe('1048576')
}, 30_000)

it('V01 refuses a request it cannot read, and a live line from elsewhere [cap:WORK-H4]', async () => {
  const closes = 'connection: close\r\n'
  expect(await says(`GET http://elsewhere/ HTTP/1.1\r\nhost: localhost\r\n${closes}\r\n`)).toMatch(/^HTTP\/1\.1 400 /)
  expect(await says(`GET / HTTP/1.1\r\nhost: localhost\r\nlong: ${'x'.repeat(40_000)}\r\n\r\n`)).toMatch(
    /^HTTP\/1\.1 431 /,
  )
  const upgrade =
    'connection: upgrade\r\nupgrade: websocket\r\nsec-websocket-version: 13\r\nsec-websocket-key: dGhlIHNhbXBsZSBub25jZQ==\r\n'
  expect(await says(`GET /live HTTP/1.1\r\nhost: localhost\r\norigin: http://elsewhere\r\n${upgrade}\r\n`)).toMatch(
    /^HTTP\/1\.1 403 /,
  )
  expect(await says(`GET /other HTTP/1.1\r\nhost: localhost\r\n${upgrade}\r\n`)).toMatch(/^HTTP\/1\.1 403 /)
})
