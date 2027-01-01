import { request } from 'node:http'
import { Effect } from 'effect'
import { expect, it } from 'vitest'
import { startExampleChat } from './example-chat.ts'

interface Said {
  readonly status: number
  readonly text: string
}
function asks(port: number, host: string, origin: string): Promise<Said> {
  return new Promise((go, fail) => {
    request({ host: '127.0.0.1', port, path: '/office-token', method: 'POST', headers: { host, origin } }, (answer) => {
      let text = ''
      answer.on('data', (part: Buffer) => (text += part.toString()))
      answer.on('end', () => {
        go({ status: answer.statusCode ?? 0, text })
      })
    })
      .on('error', fail)
      .end()
  })
}

it('U05 P03 gives the sign-in of the example only to its own address, whatever name a website points at it', async () => {
  const signed = /[\w-]+\.[\w-]+\.[\w-]+/,
    secret = 'a secret for tests that nobody else knows'
  const chat = await Effect.runPromise(
    startExampleChat({
      office: 'http://localhost:4100',
      key: { address: 'http://localhost:4100', secret, organisation: { id: 'o', name: 'Example' } },
      port: 0,
      folder: '.',
      person: { id: 'p', name: 'Pat' },
      report: () => undefined,
    }),
  )
  try {
    const port = Number(new URL(chat.address).port),
      own = `localhost:${port}`,
      evil = `evil.test:${port}`,
      signedPage: unknown = expect.stringMatching(signed)
    expect(await asks(port, own, `http://${own}`)).toEqual({ status: 200, text: signedPage })
    expect(await asks(port, evil, `http://${evil}`)).toEqual({ status: 403, text: '' })
    expect((await asks(port, own, `http://${evil}`)).text).not.toMatch(signed)
  } finally {
    await Effect.runPromise(chat.close)
  }
})
