import { mkdtemp, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { ArtifactId, isRefusal } from '@office/core'
import { expect, it } from 'vitest'
import { boardFrames } from './board-frames.ts'
import { fileWorkers } from './start-server.ts'
import { workerService } from './worker-service.ts'

const fonts = () => new URL('../../../draw/fonts/', import.meta.url)
const now = '2026-12-19T00:00:00Z'
const type = 'board'
const title = 'Frames'
const begin = { type, from: { kind: 'empty', title }, now } as const

async function exercise(sockets?: readonly string[]) {
  const errors: unknown[] = []
  const pool = fileWorkers(fonts(), (error) => errors.push(error), {
    workers: 1,
    boardFrames: true,
    ...(sockets === undefined ? {} : { sockets }),
  })
  try {
    const [made] = await Promise.allSettled([pool.run('begin', begin, ['one'])])
    expect(made.status).toBe('fulfilled')
    if (made.status !== 'fulfilled') throw made.reason
    if (isRefusal(made.value)) throw new Error(made.value.message)
    const file = boardFrames().open(made.value.snapshot)
    let n = 0
    const context = {
      author: 'u_1',
      now,
      ids: { next: () => String(++n) },
      upload: () => undefined,
      linked: () => undefined,
    }
    const frame = { edit: 'addFrame', label: 'Plan', x: 1e12, y: 10, width: 100, height: 80, clip: true }
    const edits = [
      frame,
      { ...frame, x: frame.x + 10, y: 20, label: 'Notes' },
      { edit: 'reparentFrame', id: 'b_2', parent: 'b_1' },
      { edit: 'moveFrame', id: 'b_1', x: -500, y: 200 },
    ]
    const result = file.request(edits, context, { now, fresh: 'no' })
    if ('refusal' in result) throw new Error(result.refusal.message)
    const of = { name: 'sample', title, type, from: 1, revision: 1, snapshot: file.save(), changes: [] }
    const ask = { what: 'object', place: 'b_2', after: undefined, limit: 1, role: 'viewer' } as const
    const actual = await pool.run('read', { of, ask }, ['one'])
    expect(await pool.run('save', { of }, ['one'])).toEqual(of.snapshot)
    expect(
      await pool.run('write', { of, how: { copy: 'full', format: 'office', place: undefined } }, ['one']),
    ).toMatchObject({ refused: 'unsupported' })
    expect(errors).toEqual([])
    return actual
  } finally {
    await pool.close()
  }
}

it('V11 uses the opted-in Board provider in a capped file worker [cap:WORK-K2] [cap:BO-01] [cap:BO-02]', async () => {
  expect(await exercise()).toMatchObject({
    part: { objects: [{ text: 'Notes', frame: { x: -490, y: 210, parent: 'b_1' } }] },
  })
}, 60_000)
it('V11 carries the Board provider choice to a private worker socket [cap:WORK-K2] [cap:BO-01] [cap:BO-02]', async () => {
  const root = await mkdtemp(join(tmpdir(), 'frame-slot-')),
    path = join(root, 'work')
  const slot = workerService(() => 0)
  await new Promise<void>((done) => {
    slot.listen(path, done)
  })
  try {
    expect(await exercise([path])).toMatchObject({
      part: { objects: [{ text: 'Notes', frame: { x: -490, y: 210, parent: 'b_1' } }] },
    })
  } finally {
    await new Promise<void>((done) => {
      slot.close(() => {
        done()
      })
    })
    await rm(root, { recursive: true, force: true })
  }
}, 60_000)
it('V11 refuses Board startup in a default file worker [cap:WORK-K2]', async () => {
  const reports: unknown[] = []
  const pool = fileWorkers(fonts(), (error) => reports.push(error), { workers: 1 })
  try {
    const [answer] = await Promise.allSettled([pool.run('begin', begin, ['one'])])
    expect(answer).toMatchObject({ status: 'fulfilled', value: { refused: 'unsupported' } })
    expect(reports).toEqual([])
  } finally {
    await pool.close()
  }
}, 60_000)

it('V11 keeps Board reads, comparisons and copies closed when only a payload requests frames [cap:WORK-K2]', async () => {
  const reports: unknown[] = []
  const pool = fileWorkers(fonts(), (error) => reports.push(error), { workers: 1 })
  try {
    const of = { name: 'sample', title, type, from: 0, revision: 0, snapshot: boardFrames().empty(title), changes: [] }
    const ask = { what: 'outline', place: undefined, after: undefined, limit: 1, role: 'viewer' } as const
    const read = { of, ask, boardFrames: true }
    const result = await Promise.allSettled([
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
    const unavailable = { status: 'fulfilled', value: { refused: 'unsupported' } }
    expect(result).toMatchObject([unavailable, unavailable, unavailable])
    expect(reports).toEqual([])
  } finally {
    await pool.close()
  }
}, 60_000)
