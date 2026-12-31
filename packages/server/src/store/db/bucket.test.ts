import { expect, it } from 'vitest'
import { signed } from './bucket.ts'

const nothing = 'e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855'

it('V02 signs the example of Amazon with the signature that Amazon gives for it', () => {
  const its = signed(
    {
      region: 'us-east-1',
      accessKeyId: 'AKIAIOSFODNN7EXAMPLE',
      secretAccessKey: 'wJalrXUtnFEMI/K7MDENG/bPxRfiCYEXAMPLEKEY',
    },
    {
      method: 'GET',
      url: new URL('https://examplebucket.s3.amazonaws.com/?max-keys=2&prefix=J'),
      print: nothing,
      now: new Date('2013-05-24T00:00:00.000Z'),
    },
  )
  expect(its['authorization']).toContain('34b48302e7b5fa45bde8084f4b7868a86f0a534bc59db6670ed5711ef69dc6f7')
})

it('V02 signs a name with unusual letters as another S3 program does [cap:WORK-H1]', async () => {
  const keys = { region: 'auto', accessKeyId: 'some-id', secretAccessKey: 'only/for+tests' },
    heard: { readonly url: string; readonly time: string; readonly print: string; readonly said: string }[] = [],
    service = Bun.serve({
      hostname: '127.0.0.1',
      port: 0,
      fetch: (request) => {
        const its = (name: string): string => request.headers.get(name) ?? ''
        heard.push({
          url: request.url,
          time: its('x-amz-date'),
          print: its('x-amz-content-sha256'),
          said: its('authorization'),
        })
        return new Response('its bytes')
      },
    })
  try {
    const other = new Bun.S3Client({ ...keys, endpoint: service.url.origin, bucket: 'office' })
    await other.file("files/auth0|org:1@x.y/a_1/(1)'.xlsx").arrayBuffer()
    const [{ url, time, print, said } = { url: service.url.href, time: '', print: '', said: '' }] = heard,
      now = new Date(time.replace(/^(....)(..)(..T..)(..)(..Z)$/, '$1-$2-$3:$4:$5')),
      own = signed(keys, { method: 'GET', url: new URL(url), print, now })['authorization'] ?? '',
      signatureIn = (text: string) => /Signature=(\w+)/.exec(text)?.[1]
    expect(signatureIn(own)).toBe(signatureIn(said))
    expect(signatureIn(own)).toMatch(/^\w{64}$/)
  } finally {
    await service.stop(true)
  }
})
