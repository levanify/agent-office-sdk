import { once } from 'node:events'
import { connect } from 'node:net'
import { scheduler } from 'node:timers/promises'
import { expect, it } from 'vitest'
import { makePlace, openOffice } from './test-office.ts'

it('V01 accepts an active upload that outlasts the wait between requests [cap:WORK-H4]', async () => {
  const place = await makePlace()
  const office = openOffice(place, {
    morePages: [
      {
        method: 'POST',
        path: '/local-upload',
        answer: async (request) => new Response('received ' + (await request.text())),
      },
    ],
  })
  try {
    const listening = await office.listen({ port: 0 })
    const delay = new AbortController()
    const client = connect(listening.port, '127.0.0.1')
    try {
      await once(client, 'connect')
      let response = ''
      client.setEncoding('utf8')
      client.on('data', (text: string) => {
        response += text
      })
      const closed = once(client, 'close').then(() => true)
      client.write('POST /local-upload HTTP/1.1\r\nHost: localhost\r\nConnection: close\r\nContent-Length: 13\r\n\r\nx')
      for (const piece of ['abcdef', 'ghijkl']) {
        if (await Promise.race([closed, scheduler.wait(42_000, { signal: delay.signal })])) break
        client.write(piece)
      }
      await Promise.race([closed, scheduler.wait(5_000, { signal: delay.signal })])
      expect(response).toContain('received xabcdefghijkl')
      expect(response).toMatch(/^HTTP\/1\.1 200 /)
    } finally {
      delay.abort()
      client.destroy()
    }
  } finally {
    await office.close()
    await place.drop()
  }
}, 110_000)
