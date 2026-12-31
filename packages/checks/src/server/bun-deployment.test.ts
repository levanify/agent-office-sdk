import { execFile } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import { promisify } from 'node:util'
import { expect, it } from 'vitest'
import { Schema } from 'effect'

it('V01 resolves an offline Bun initializer and retains the server and tool restrictions in Compose [cap:WORK-H4]', async () => {
  const file = fileURLToPath(new URL('../../../../packaging/container/compose.yaml', import.meta.url))
  const { stdout } = await promisify(execFile)(
    'docker',
    ['compose', '--profile', 'tools', '--env-file', '/dev/null', '--file', file, 'config', '--format', 'json'],
    {
      env: { PATH: process.env['PATH'], HOME: process.env['HOME'] },
    },
  )
  const service = Schema.Struct({
    image: Schema.String,
    cap_drop: Schema.Array(Schema.String),
    security_opt: Schema.Array(Schema.String),
    volumes: Schema.Array(Schema.Struct({ target: Schema.String, read_only: Schema.optional(Schema.Boolean) })),
  })
  const initializer = Schema.Struct({
    command: Schema.Array(Schema.String),
    network_mode: Schema.String,
    image: Schema.String,
  })
  const { services } = Schema.decodeUnknownSync(
    Schema.Struct({ services: Schema.Struct({ secrets: initializer, server: service, tools: service }) }),
  )(JSON.parse(stdout))
  expect(services.secrets.network_mode).toBe('none')
  expect(services.secrets.image).toBe(services.server.image)
  for (const item of [services.server, services.tools]) {
    expect(item.cap_drop).toContain('ALL')
    expect(item.security_opt).toContain('no-new-privileges:true')
    expect(item.volumes.find((volume) => volume.target === '/secrets')?.read_only).toBe(true)
  }
  expect(services.secrets.command).toEqual(['bun', '--no-env-file', '--no-install', 'server/make-secrets.js'])
})
