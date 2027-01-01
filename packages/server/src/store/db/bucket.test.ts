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

it('V02 signs a name with unusual letters as another S3 program does [cap:WORK-H1]', () => {
  const saidByAnother = 'e5545f5fa5d99081427dd65aace5564dd254adf395d0fe901559ee7abb5ea409'
  const own = signed(
    { region: 'auto', accessKeyId: 'some-id', secretAccessKey: 'only/for+tests' },
    {
      method: 'GET',
      url: new URL('http://127.0.0.1:4599/office/files/auth0%7Corg%3A1%40x.y/a_1/%281%29%27.xlsx'),
      print: 'UNSIGNED-PAYLOAD',
      now: new Date('2027-01-01T10:46:46.000Z'),
    },
  )['authorization']
  expect(own).toContain(`Signature=${saidByAnother}`)
})
