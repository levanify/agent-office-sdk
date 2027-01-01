import { Agent, request } from 'node:http'
import { expect, it } from 'vitest'
import { makePlace, openOffice } from './test-office.ts'

it('V11 answers the next request on a connection after a large form that nobody read [cap:WORK-H4]', async () => {
  const place = await makePlace(),
    office = openOffice(place, {
      morePages: [{ method: 'POST', path: '/unread', answer: () => new Response('answered') }],
    }),
    agent = new Agent({ keepAlive: true, maxSockets: 1 })
  try {
    const { port } = await office.listen({ port: 0 }),
      isReused = async (size: number): Promise<boolean> => {
        const asked = request({ agent, host: '127.0.0.1', port, method: 'POST', path: '/unread', timeout: 5_000 })
        asked.once('timeout', () => asked.destroy(new Error('There was no answer in five seconds')))
        const answered = new Promise<number | undefined>((resolve, reject) => {
          asked.once('error', reject)
          asked.once('response', (answer) => {
            answer.resume()
            answer.once('end', () => {
              resolve(answer.statusCode)
            })
          })
        })
        asked.end('x'.repeat(size))
        expect(await answered).toBe(200)
        return asked.reusedSocket
      }
    expect(await isReused(600_000)).toBe(false)
    expect(await isReused(10)).toBe(true)
  } finally {
    agent.destroy()
    await office.close()
    await place.drop()
  }
})
