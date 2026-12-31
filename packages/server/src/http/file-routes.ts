import { type Page, type Ask, get, idIn, post } from './route.ts'
import { Effect } from 'effect'
import { isRefusal, refuse } from '@office/core'
import { giveExport, giveSource, sizeToArrive, snapshotOf, takeUpload } from '../actions/moving-files.ts'
import { answered, bytesOf, refused, bytesAnswered, json } from './answers.ts'
import { attached, named } from './attached.ts'
import { addressOf, keyOf } from './caller.ts'
import type { Doors } from './doors.ts'

const binary = 'application/octet-stream'
export function fileRoutes(doors: Doors): readonly Page[] {
  const { desk } = doors
  const tooOften = (ask: Ask, id: string): boolean =>
    !doors.pace.isWithin('oneLink', id) || !doors.pace.isWithin('linksFromOneAddress', addressOf(ask, doors))
  return [
    get('/v1/files/:id/snapshot', (ask) =>
      Effect.gen(function* () {
        const key = keyOf(ask, doors),
          sent = isRefusal(key) ? key : yield* snapshotOf(desk, key, idIn(ask))
        if (isRefusal(sent)) return refused(sent)
        return bytesAnswered(sent.bytes, {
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
    ),
    post('/v1/ticket', (ask) =>
      Effect.gen(function* () {
        const key = keyOf(ask, doors),
          me = isRefusal(key) ? key : yield* doors.settings.me(key)
        if (isRefusal(key) || isRefusal(me))
          return refused(isRefusal(key) ? key : refuse('no_session', 'Sign in again. This session has ended'))
        return json({ ticket: yield* doors.tickets.keep(key) })
      }),
    ),
    {
      method: 'PUT',
      path: '/v1/uploads/:id',
      answer: (ask) =>
        Effect.gen(function* () {
          const id = idIn(ask),
            key = ask.query['key'] ?? ''
          if (tooOften(ask, id)) return refused(refuse('too_many', 'This is too much at once. Wait a minute'))
          const size = yield* sizeToArrive(desk, id, key)
          if (isRefusal(size)) return refused(size)
          const bytes = yield* bytesOf(ask.request, size)
          return isRefusal(bytes) ? refused(bytes) : answered(yield* takeUpload(desk, id, key, bytes))
        }),
    },
    get('/v1/downloads/:id', (ask) =>
      Effect.gen(function* () {
        if (tooOften(ask, idIn(ask))) return refused(refuse('too_many', 'This is too much at once. Wait a minute'))
        const file = yield* giveExport(desk, idIn(ask), ask.query['key'] ?? '')
        return isRefusal(file) ? refused(file) : attached(file)
      }),
    ),
    get('/v1/sources/:id', (ask) =>
      Effect.gen(function* () {
        const key = keyOf(ask, doors),
          file = isRefusal(key) ? key : yield* giveSource(desk, key, idIn(ask))
        if (isRefusal(file)) return refused(file)
        return bytesAnswered(file.bytes, {
          'content-type': file.type,
          'content-disposition': named('inline', file.name),
          'cache-control': 'private, no-store',
          'x-office-title': encodeURIComponent(file.name),
          ...(file.pages === null ? {} : { 'x-office-pages': String(file.pages) }),
        })
      }),
    ),
  ]
}
