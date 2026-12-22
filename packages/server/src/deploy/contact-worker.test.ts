import { mkdtemp, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { ArtifactId } from '@office/core'
import { bytesOfText } from '@office/ooxml'
import { expect, it } from 'vitest'
import { fileWorkers } from './start-server.ts'
import { workerService } from './worker-service.ts'

const fonts = () => new URL('../../../draw/fonts/', import.meta.url)
const type = 'records',
  title = 'People',
  now = '2026-12-19T00:00:00Z'
const begin = { type, from: { kind: 'empty', title }, now } as const

it('V11 isolates contact tasks from a Board-only pool even when payloads request contacts [cap:RT-01]', async () => {
  const errors: unknown[] = []
  const pool = fileWorkers(fonts(), (error) => errors.push(error), { workers: 1, boardFrames: true })
  try {
    const of = {
      name: 'sample',
      title,
      type,
      from: 0,
      revision: 0,
      snapshot: bytesOfText(JSON.stringify({ version: 1, title, tables: [] })),
      changes: [],
    }
    const read = {
      of,
      ask: { what: 'outline', place: undefined, after: undefined, limit: 1, role: 'viewer' },
      contactTables: true,
    } as const
    const actual = await Promise.allSettled([
      pool.run('begin', begin, ['one']),
      pool.run('read', read, ['one']),
      pool.run('compare', { before: of, after: of }, ['one']),
      pool.run(
        'begin',
        {
          type: 'document',
          now,
          from: { kind: 'copy', of, role: 'viewer', from: ArtifactId.parse('a_source'), title },
        },
        ['one'],
      ),
    ])
    for (const result of actual)
      expect(result).toMatchObject({ status: 'fulfilled', value: { refused: 'unsupported' } })
    expect(errors).toEqual([])
  } finally {
    await pool.close()
  }
}, 60_000)
it('V11 carries opt-in record creation to a private socket independently of Boards [cap:RT-01]', async () => {
  const root = await mkdtemp(join(tmpdir(), 'contact-slot-')),
    path = join(root, 'work')
  const slot = workerService(() => 0)
  await new Promise<void>((done) => {
    slot.listen(path, done)
  })
  const errors: unknown[] = []
  const pool = fileWorkers(fonts(), (error) => errors.push(error), { workers: 1, sockets: [path], contactTables: true })
  try {
    const results = await Promise.allSettled([
      pool.run('begin', begin, ['one']),
      pool.run('begin', { ...begin, type: 'board' }, ['one']),
    ])
    expect(results).toMatchObject([
      { status: 'fulfilled', value: { snapshot: bytesOfText(JSON.stringify({ version: 1, title, tables: [] })) } },
      { status: 'fulfilled', value: { refused: 'unsupported' } },
    ])
    expect(errors).toEqual([])
  } finally {
    await pool.close()
    await new Promise<void>((done) => {
      slot.close(() => {
        done()
      })
    })
    await rm(root, { recursive: true, force: true })
  }
}, 60_000)
