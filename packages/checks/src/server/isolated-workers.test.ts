import { parse } from 'yaml'
import { mkdtemp, readFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { isRefusal } from '@office/core'
import { fileWorkers } from '@office/server'

it('V11 refuses work if the configured isolated worker is unavailable instead of starting an unrestricted file worker [cap:WORK-H1]', async () => {
  const root = await mkdtemp(join(tmpdir(), 'no-worker-'))
  const settings = { workers: 1, sockets: [join(root, 'missing.sock')], secondsToStart: 3 }
  const pool = fileWorkers(new URL('../../../draw/fonts/', import.meta.url), () => undefined, settings)
  try {
    const result = await pool.run(
      'begin',
      { type: 'spreadsheet', from: { kind: 'empty', title: 'Budget' }, now: '2026-12-19T00:00:00Z' },
      ['one'],
    )
    expect(isRefusal(result) ? result.refused : 'created').toBe('again')
  } finally {
    await pool.close()
    await rm(root, { recursive: true, force: true })
  }
})

it('V11 gives each packaged file worker its own capped offline service and private socket [cap:WORK-H1]', async () => {
  const source = await readFile(new URL('../../../../packaging/container/compose.yaml', import.meta.url), 'utf8')
  const { services } = Schema.decodeUnknownSync(
    Schema.Struct({ services: Schema.Record(Schema.String, Schema.Record(Schema.String, Schema.Unknown)) }),
  )(parse(source, { merge: true }))
  for (const name of ['first', 'second']) {
    const slot = services[name]
    expect(slot).toMatchObject({
      network_mode: 'none',
      mem_limit: '${OFFICE_WORKER_MEMORY:-2048}m',
      memswap_limit: '${OFFICE_WORKER_MEMORY:-2048}m',
      read_only: true,
      security_opt: ['no-new-privileges:true'],
      cap_drop: ['ALL'],
      volumes: [name + ':/worker'],
    })
    expect(slot?.['environment']).toEqual({ OFFICE_RUST_ENGINE: '${OFFICE_RUST_ENGINE:-}' })
    expect(slot?.['ports']).toBeUndefined()
    expect(services['server']?.['volumes']).toContain(name + ':/workers/' + name + ':ro')
  }
  expect(services['server']?.['environment']).toMatchObject({
    OFFICE_ISOLATED_WORKERS: 'required',
    OFFICE_WORKER_MEMORY: '${OFFICE_WORKER_MEMORY:-2048}',
  })
})
