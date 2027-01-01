import { createServer } from 'node:http'
import { CannotStart } from '@office/server'
import { describe, expect, it } from 'vitest'
import { Effect, Schema } from 'effect'
import { type Environment, filledIn, readSettings } from './settings.ts'
import { OutsideFailed } from './outside.ts'
import { trialIn } from './trial.ts'

const whole: Environment = {
  PATH: '/bin',
  OFFICE_ADDRESS: 'https://office.example.com',
  OFFICE_DATABASE: 'postgres://office_owner@database:5432/office',
  OFFICE_DATABASE_PASSWORD: 'p@ss/word',
  OFFICE_FILES: '/data/files',
}
const trial = { days: 14, files: 100, agentWork: 200, requests: null, agentWorkOfAllTrials: 500, letters: 'print' }
const files: Readonly<Record<string, string>> = {
  '/run/trial': JSON.stringify(trial),
  '/run/password': 'from a file\n',
  '/run/empty': '\n',
  '/run/licence': 'a.b.c',
  '/run/broken': '{',
}
const readFile = (path: string): Effect.Effect<string, OutsideFailed> => {
  const text = files[path]
  return text === undefined
    ? Effect.fail(new OutsideFailed({ cause: new Error(`ENOENT ${path}`) }))
    : Effect.succeed(text)
}
const read = (more: Environment = {}, publicKey?: string) =>
  Effect.runPromise(readSettings({ ...whole, ...more }, readFile, publicKey))

const complaint = (more: Environment, publicKey?: string): Promise<string | undefined> =>
  read(more, publicKey).then(
    () => undefined,
    (error: unknown) => {
      if (error instanceof CannotStart) return error.message
      throw error
    },
  )

describe('the settings of a server', () => {
  it('V01 reads everything from the environment', async () => {
    expect(await read()).toEqual({
      address: 'https://office.example.com',
      port: 4100,
      host: '127.0.0.1',
      files: '/data/files',
      database: { owner: 'postgres://office_owner:p%40ss%2Fword@database:5432/office', password: 'p@ss/word' },
      alsoFrom: [],
    })
  })
  it('V01 takes secrets from files, and the file before the environment', async () => {
    expect(await read({ OFFICE_DATABASE_PASSWORD_FILE: '/run/password' })).toMatchObject({
      database: { password: 'from a file' },
    })
  })
  it('V02 takes the pages of a customer, also with a slash at the end', async () => {
    expect(
      await read({
        OFFICE_OTHER_ADDRESSES: 'https://crm.example.com/, http://localhost:3000',
        OFFICE_PORT: '8080',
        OFFICE_HOST: '0.0.0.0',
        OFFICE_SERVER_NAME: 'one',
      }),
    ).toMatchObject({
      alsoFrom: ['https://crm.example.com', 'http://localhost:3000'],
      port: 8080,
      host: '0.0.0.0',
      server: 'one',
    })
  })
  const bucket = {
    S3_BUCKET: 'office',
    S3_ENDPOINT: 'https://account.r2.cloudflarestorage.com',
    AWS_ACCESS_KEY_ID: 'some-id',
    AWS_SECRET_ACCESS_KEY: 'some/secret',
  }
  it('V02 keeps the files in a bucket when one is named, and in the folder otherwise [cap:WORK-H1]', async () => {
    const its = {
      bucket: 'office',
      endpoint: 'https://account.r2.cloudflarestorage.com',
      region: 'auto',
      accessKeyId: 'some-id',
      secretAccessKey: 'some/secret',
    }
    expect((await read(bucket)).files).toEqual(its)
    expect((await read({ ...bucket, S3_REGION: 'eu-west-1', OFFICE_FILES: undefined })).files).toEqual({
      ...its,
      region: 'eu-west-1',
    })
    expect((await read({ ...bucket, S3_ENDPOINT: 'https://storage.example.com/v1/s3' })).files).toMatchObject({
      endpoint: 'https://storage.example.com/v1/s3',
    })
    expect((await read({ ...bucket, S3_BUCKET: '' })).files).toBe('/data/files')
    expect(await complaint({ ...bucket, AWS_SECRET_ACCESS_KEY: '' })).toContain('Set AWS_SECRET_ACCESS_KEY')
    expect(await complaint({ ...bucket, S3_ENDPOINT: 'account.r2.cloudflarestorage.com/office' })).toContain(
      'S3_ENDPOINT is "account.r2.cloudflarestorage.com/office"',
    )
    expect(await complaint({ OFFICE_FILES: '' })).toContain('S3_BUCKET')
  })
  it('V02 takes the address of a pooler beside the database itself, and how many connections it may open', async () => {
    const pooler = 'postgres://office_owner@pooler:6432/office'
    expect((await read({ OFFICE_DATABASE_POOLER: pooler, OFFICE_DATABASE_CONNECTIONS: '5' })).database).toEqual({
      owner: 'postgres://office_owner:p%40ss%2Fword@database:5432/office',
      pooler: 'postgres://office_owner:p%40ss%2Fword@pooler:6432/office',
      password: 'p@ss/word',
      mostConnections: 5,
    })
    expect(await complaint({ OFFICE_DATABASE_POOLER: 'postgres://a:b@pooler/office' })).toContain(
      'OFFICE_DATABASE_POOLER has a password in it',
    )
    for (const wrong of ['4', 'many', '5.5', '-5'])
      expect(await complaint({ OFFICE_DATABASE_CONNECTIONS: wrong })).toContain('at least 5')
  })
  it('V01 takes more memory for the processes that read and write large files', async () => {
    expect(await read({ OFFICE_WORKER_MEMORY: '4096' })).toMatchObject({ workerMemory: 4096 })
    expect('workerMemory' in (await read({ OFFICE_WORKER_MEMORY: '2048' }))).toBe(false)
  })
  it('V01 calculates with the usual engine unless a file with another one is named', async () => {
    expect('rustEngine' in (await read({}))).toBe(false)
    expect('rustEngine' in (await read({ OFFICE_RUST_ENGINE: ' ' }))).toBe(false)
    expect(await read({ OFFICE_RUST_ENGINE: 'off' })).toMatchObject({ rustEngine: false })
    expect(await read({ OFFICE_RUST_ENGINE: '/data/engine.wasm' })).toMatchObject({ rustEngine: '/data/engine.wasm' })
  })
  it.each<readonly [string, Environment]>([
    ['OFFICE_ADDRESS', { OFFICE_ADDRESS: undefined }],
    ['OFFICE_ADDRESS', { OFFICE_ADDRESS: '  ' }],
    ['OFFICE_ADDRESS', { OFFICE_ADDRESS: 'office.example.com' }],
    ['OFFICE_ADDRESS', { OFFICE_ADDRESS: 'https://example.com/office' }],
    ['OFFICE_DATABASE', { OFFICE_DATABASE: undefined }],
    ['OFFICE_DATABASE', { OFFICE_DATABASE: 'mysql://office@database/office' }],
    ['OFFICE_DATABASE_PASSWORD', { OFFICE_DATABASE: 'postgres://office:secret@database/office' }],
    ['OFFICE_DATABASE_PASSWORD', { OFFICE_DATABASE_PASSWORD: undefined }],
    ['OFFICE_DATABASE_PASSWORD_FILE', { OFFICE_DATABASE_PASSWORD_FILE: '/run/nothing' }],
    ['OFFICE_DATABASE_PASSWORD_FILE', { OFFICE_DATABASE_PASSWORD_FILE: '/run/empty' }],
    ['OFFICE_FILES', { OFFICE_FILES: '' }],
    ['OFFICE_PORT', { OFFICE_PORT: 'http' }],
    ['OFFICE_PORT', { OFFICE_PORT: '70000' }],
    ['OFFICE_WORKER_MEMORY', { OFFICE_WORKER_MEMORY: '4 GB' }],
    ['OFFICE_WORKER_MEMORY', { OFFICE_WORKER_MEMORY: '512' }],
    ['OFFICE_OTHER_ADDRESSES', { OFFICE_OTHER_ADDRESSES: 'https://a.example.com, *' }],
    ['OFFICE_TRIAL_FILE', { OFFICE_TRIAL_FILE: '/run/password' }],
    ['OFFICE_TRIAL_FILE', { OFFICE_TRIAL_FILE: '/run/broken' }],
    ['OFFICE_LICENCE_FILE', { OFFICE_LICENCE_FILE: '/run/licence' }],
    ['OFFICE_ADRESS', { OFFICE_ADRESS: 'https://office.example.com' }],
  ])('V01 names %s when it is missing or wrong', async (name, more) => {
    const said = await complaint(more)
    expect({ names: said?.includes(name), shows: said?.includes('secret@') }).toEqual({ names: true, shows: false })
  })
  it('V06 has trials only when a file says so, and never in a copy for one customer', async () => {
    expect((await read()).plans).toBeUndefined()
    expect((await read({ OFFICE_TRIAL_FILE: '/run/trial' })).plans).toMatchObject({
      trial: { name: 'Trial', days: 14, files: 100, requests: null },
      agentWorkOfAllTrials: 500,
    })
    expect(
      await complaint({ OFFICE_TRIAL_FILE: '/run/trial', OFFICE_LICENCE_FILE: '/run/licence' }, 'a key'),
    ).toContain('OFFICE_TRIAL_FILE')
  })
  it('V06 hands each letter to the service that the file names, with its secret, and says when that did not work', async () => {
    const came: unknown[] = [],
      service = createServer((asks, answer) => {
        let body = ''
        asks.on('data', (part) => {
          body += String(part)
        })
        asks.on('end', () => {
          came.push([asks.headers.authorization, Schema.decodeUnknownSync(Schema.Unknown)(JSON.parse(body))])
          answer.writeHead(came.length === 1 ? 200 : 500).end('{}')
        })
      })
    await new Promise<void>((go) => {
      service.listen(0, '127.0.0.1', go)
    })
    const at = service.address(),
      address = `http://127.0.0.1:${typeof at === 'object' && at !== null ? at.port : 0}/emails`
    const { letters } = await Effect.runPromise(
        trialIn(
          JSON.stringify({ ...trial, letters: { address, from: 'office@example.com', secret: 'key-1' } }),
          () => undefined,
        ),
      ),
      letter = {
        which: 'last',
        organisation: 'org_1',
        to: ['ana@acme.test'],
        subject: 'Hello',
        text: 'Open this',
      } as const
    await letters?.(letter)
    expect(came).toEqual([
      ['Bearer key-1', { from: 'office@example.com', to: ['ana@acme.test'], subject: 'Hello', text: 'Open this' }],
    ])
    await expect(letters?.(letter)).rejects.toBeInstanceOf(Error)
    await new Promise<void>((go) => {
      service.close(() => {
        go()
      })
    })
  })
  it('V03 asks for a licence file in a copy that needs one', async () => {
    expect((await complaint({}, 'a key'))?.includes('OFFICE_LICENCE_FILE')).toBe(true)
    expect(await read({ OFFICE_LICENCE_FILE: '/run/licence' }, 'a key')).toMatchObject({
      licence: { file: 'a.b.c', publicKey: 'a key' },
    })
  })
  it('V03 takes a setting that is blank as one that nobody gave', () => {
    expect([{}, { PORT: '' }, { PORT: ' ' }, { PORT: '80' }].map((its) => filledIn(its, 'PORT'))).toEqual([
      undefined,
      undefined,
      undefined,
      '80',
    ])
  })
})
