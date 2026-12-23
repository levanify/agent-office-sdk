import { generateKeyPairSync } from 'node:crypto'
import { createServer, request } from 'node:http'
import { expect, it } from 'vitest'
import { startExampleChat } from './example-chat.ts'

function asks(port: number, host: string, origin: string | undefined): Promise<{ status: number; text: string }> {
  return new Promise((go, fail) => {
    const headers = { host, ...(origin === undefined ? {} : { origin }) }
    request({ host: '127.0.0.1', port, path: '/office-token', method: 'POST', headers }, (answer) => {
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
  const office = createServer((_, response) => response.end(JSON.stringify({ token: 'the-token' })))
  await new Promise<void>((go) => office.listen(0, '127.0.0.1', go))
  const at = office.address(),
    { privateKey } = generateKeyPairSync('ed25519', {
      privateKeyEncoding: { type: 'pkcs8', format: 'pem' },
      publicKeyEncoding: { type: 'spki', format: 'pem' },
    })
  const chat = await startExampleChat({
    office: `http://127.0.0.1:${typeof at === 'object' && at !== null ? at.port : 0}`,
    key: { id: 'k', algorithm: 'EdDSA', issuer: 'o', audience: 'a', privateKey },
    port: 0,
    folder: '.',
    person: { id: 'p', name: 'Pat', email: 'pat@example.com' },
    report: () => undefined,
  })
  try {
    const port = Number(new URL(chat.address).port),
      own = `localhost:${port}`,
      evil = `evil.test:${port}`
    expect(await asks(port, own, `http://${own}`)).toEqual({ status: 200, text: 'the-token' })
    expect(await asks(port, evil, `http://${evil}`)).toEqual({ status: 403, text: '' })
    expect((await asks(port, own, `http://${evil}`)).text).not.toContain('the-token')
  } finally {
    await chat.close()
    office.close()
  }
})
