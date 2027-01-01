import { parse } from 'yaml'
import { CannotStart } from '@office/server'
import { readFile } from 'node:fs/promises'
import { expect, it } from 'vitest'
import { Effect, Schema } from 'effect'
import { type Environment, readSettings } from './settings.ts'

it('V01 starts with the required worker isolation declared by Compose and rejects unknown modes [cap:WORK-H4]', async () => {
  const compose = await readFile(new URL('../../../packaging/container/compose.yaml', import.meta.url), 'utf8')
  const server = Schema.Struct({ environment: Schema.Struct({ OFFICE_ISOLATED_WORKERS: Schema.Literal('required') }) })
  const { services } = Schema.decodeUnknownSync(Schema.Struct({ services: Schema.Struct({ server }) }))(
    parse(compose, { merge: true }),
  )
  const accepts = async (settings: Environment) => {
    const environment = {
      OFFICE_DATABASE: 'postgres://office_owner@database:5432/office',
      OFFICE_DATABASE_PASSWORD_FILE: '/test',
      OFFICE_ADDRESS: 'http://localhost:4100',
      OFFICE_FILES: '/data/files',
      ...settings,
    }
    try {
      const loaded = await Effect.runPromise(readSettings(environment, () => Effect.succeed('fixture'), undefined))
      return loaded.port === 4100
    } catch (error) {
      if (error instanceof CannotStart) return false
      throw error
    }
  }
  expect(await accepts(services.server.environment)).toBe(true)
  expect(await accepts({})).toBe(true)
  for (const mode of ['', 'off', 'required ', 'optional', 'true'])
    expect(await accepts({ OFFICE_ISOLATED_WORKERS: mode })).toBe(false)
  expect(await accepts({ OFFICE_ISOLATED_WORKER: 'required' })).toBe(false)
})
