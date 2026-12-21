import { expect, it } from 'vitest'
import { limits } from '@office/server'
import { joins } from '../server/test-office.ts'
import { Browser } from '../server/browser.ts'
import { Site } from './site.ts'

it('V11 restores the same visitor budget only in the next server minute [cap:WORK-K3]', async () => {
  let at = Math.floor(Date.now() / 60_000) * 60_000
  const site = await Site.open({}, () => new Date(at))
  try {
    const who = await joins(site.office, await site.found(), 'visitor')
    const browser = new Browser(site.address)
    const request = () => browser.get('/v1/people', { authorization: 'Bearer ' + who.key })
    for (let n = 0; n < limits.inAMinute.key; n += 20) {
      const replies = await Promise.all(Array.from({ length: Math.min(20, limits.inAMinute.key - n) }, request))
      for (const reply of replies) expect(reply.status).toBe(200)
    }
    at += 59_999
    const last = await request()
    expect(last.status).toBe(429)
    expect(last.headers.get('retry-after')).toBe('60')
    at++
    expect((await request()).status).toBe(200)
  } finally {
    await site.close()
  }
}, 90_000)
