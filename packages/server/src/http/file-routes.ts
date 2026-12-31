import { Effect } from 'effect'
import { isRefusal, refuse } from '@office/core'
import { Hono, type Context } from 'hono'
import { giveExport, giveSource, sizeToArrive, snapshotOf, takeUpload } from '../actions/moving-files.ts'
import { answered, bytesOf, refused } from './answers.ts'
import { attached, named } from './attached.ts'
import { addressOf, keyOf } from './caller.ts'
import type { Doors } from './doors.ts'

const binary = 'application/octet-stream'
export function fileRoutes(doors: Doors): Hono {
  const app = new Hono(),
    { desk } = doors
  const tooOften = (c: Context, id: string): boolean =>
    !doors.pace.isWithin('oneLink', id) || !doors.pace.isWithin('linksFromOneAddress', addressOf(c, doors))
  app.get('/v1/files/:id/snapshot', (c) =>
    Effect.gen(function* () {
      const key = keyOf(c, doors),
        sent = isRefusal(key) ? key : yield* snapshotOf(desk, key, c.req.param('id'))
      if (isRefusal(sent)) return refused(c, sent)
      return c.body(new Uint8Array(sent.bytes), 200, {
        'content-type': binary,
        'x-office-revision': String(sent.revision),
        'x-office-generation': sent.generation,
        'x-office-title': encodeURIComponent(sent.title),
        'x-office-role': sent.role,
        ...(sent.ownerControls ? { 'x-office-owner-controls': 'yes' } : {}),
        ...(sent.signed ? { 'x-office-signed': 'yes' } : {}),
        ...(sent.uploaded ? { 'x-office-uploaded': 'yes' } : {}),
      })
    }),
  )
  app.post('/v1/ticket', (c) =>
    Effect.gen(function* () {
      const key = keyOf(c, doors),
        me = isRefusal(key) ? key : yield* doors.settings.me(key)
      if (isRefusal(key) || isRefusal(me))
        return refused(c, isRefusal(key) ? key : refuse('no_session', 'Sign in again. This session has ended'))
      return c.json({ ticket: yield* doors.tickets.keep(key) })
    }),
  )
  app.put('/v1/uploads/:id', (c) =>
    Effect.gen(function* () {
      const id = c.req.param('id'),
        key = c.req.query('key') ?? ''
      if (tooOften(c, id)) return refused(c, refuse('too_many', 'This is too much at once. Wait a minute'))
      const size = yield* sizeToArrive(desk, id, key)
      if (isRefusal(size)) return refused(c, size)
      const bytes = yield* bytesOf(c.req.raw, size)
      return isRefusal(bytes) ? refused(c, bytes) : answered(c, yield* takeUpload(desk, id, key, bytes))
    }),
  )
  app.get('/v1/downloads/:id', (c) =>
    Effect.gen(function* () {
      if (tooOften(c, c.req.param('id')))
        return refused(c, refuse('too_many', 'This is too much at once. Wait a minute'))
      const file = yield* giveExport(desk, c.req.param('id'), c.req.query('key') ?? '')
      return isRefusal(file) ? refused(c, file) : attached(c, file)
    }),
  )
  app.get('/v1/sources/:id', (c) =>
    Effect.gen(function* () {
      const key = keyOf(c, doors),
        file = isRefusal(key) ? key : yield* giveSource(desk, key, c.req.param('id'))
      if (isRefusal(file)) return refused(c, file)
      return c.body(new Uint8Array(file.bytes), 200, {
        'content-type': file.type,
        'content-disposition': named('inline', file.name),
        'cache-control': 'private, no-store',
        'x-office-title': encodeURIComponent(file.name),
        ...(file.pages === null ? {} : { 'x-office-pages': String(file.pages) }),
      })
    }),
  )
  return app
}
