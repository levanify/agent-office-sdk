import { expect, it } from 'vitest'
import { realOffice } from '../access/office-with-real-files.ts'

it('P01 asks an agent without a token, or with one that nobody gave out, to sign in, and notes no error [cap:WORK-H4]', async () => {
  const its = await realOffice()
  try {
    for (const shown of [{}, { authorization: 'Bearer nonsense' }]) {
      const answer = await fetch(`${its.origin}/mcp`, {
        method: 'POST',
        headers: { 'content-type': 'application/json', accept: 'application/json, text/event-stream', ...shown },
        body: JSON.stringify({ jsonrpc: '2.0', id: 1, method: 'tools/list' }),
      })
      expect(answer.status).toBe(401)
      expect(answer.headers.get('www-authenticate')).toMatch(/^Bearer\b/)
    }
    expect(its.noted).toEqual([])
  } finally {
    await its.close()
  }
})
