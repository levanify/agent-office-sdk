import { once } from 'node:events'
import { expect, it } from 'vitest'
import type { Listening } from '@office/server'
import { makePlace, openOffice } from './test-office.ts'

it('V01 reports the actual peer and open live lines to the hosting application [cap:WORK-H4]', async () => {
  const place = await makePlace()
  let now: Listening | undefined
  const office = openOffice(place, {
    morePages: [
      {
        method: 'GET',
        path: '/local-counts',
        answer: (_request, peerAddress) =>
          Response.json({
            peerAddress,
            pendingRequests: now?.pendingRequests,
            pendingWebSockets: now?.pendingWebSockets,
          }),
      },
    ],
  })
  try {
    const listening = await office.listen({ port: 0 })
    now = listening
    const host = '127.0.0.1:' + String(listening.port)
    const counts = async (): Promise<unknown> =>
      (await fetch('http://' + host + '/local-counts', { headers: { 'x-forwarded-for': '192.0.2.10' } })).json()
    const idle = { peerAddress: '127.0.0.1', pendingRequests: 1, pendingWebSockets: 0 }
    expect(await counts()).toEqual(idle)
    const first = new WebSocket('ws://' + host + '/live')
    await once(first, 'open')
    expect(await counts()).toEqual({ ...idle, pendingWebSockets: 1 })
    const disconnected = once(first, 'close')
    first.send(new Uint8Array([1]))
    await disconnected
    expect(await counts()).toEqual(idle)
    const second = new WebSocket('ws://' + host + '/live')
    await once(second, 'open')
    const closed = once(second, 'close')
    await listening.close()
    await closed
    const again = await office.listen({ port: listening.port })
    now = again
    expect(again.port).toBe(listening.port)
    expect(await counts()).toEqual(idle)
  } finally {
    await office.close()
    await place.drop()
  }
}, 60_000)
