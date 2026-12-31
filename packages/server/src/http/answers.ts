import type { Trouble } from '../artifacts/trouble.ts'
import { isRefusal, issuesIn, readAs, refuse, type Refusal } from '@office/core'
import type { Context } from 'hono'
import { Effect, Result, type Schema } from 'effect'
import { jsonFrom } from '../access/json-from.ts'
import { limits } from '../access/limits.data.ts'

type Status = 200 | 201 | 400 | 401 | 403 | 404 | 409 | 410 | 413 | 422 | 429 | 500 | 503
const statuses: ReadonlyMap<string, Status> = new Map([
  ['no_session', 401],
  ['closed', 401],
  ['not_allowed', 403],
  ['not_found', 404],
  ['invalid', 400],
  ['unsupported', 422],
  ['password_needed', 422],
  ['wrong_password', 403],
  ['deleted', 410],
  ['too_many', 429],
  ['too_large', 413],
  ['server', 500],
  ['took_too_long', 500],
  ['again', 503],
  ['changed_since', 409],
  ['locked', 409],
  ['request_closed', 409],
  ['other_request', 409],
  ['went_back', 409],
  ['moved', 409],
])
export const statusOf = (refused: string): Status => statuses.get(refused) ?? 400
export function refused(c: Context, no: Refusal, status: Status = statusOf(no.refused)): Response {
  const wait = no.tryAgainIn ?? (no.refused === 'too_many' ? 60 : undefined)
  if (wait !== undefined) c.header('retry-after', String(wait))
  return c.json({ error: { refused: no.refused, message: no.message } }, status)
}
export const hasZero = (text: string): boolean => text.includes('\0')
export const answered = (c: Context, value: unknown): Response =>
  isRefusal(value) ? refused(c, value) : c.json(value === true ? { status: 'done' } : value)

export const bytesOf = Effect.fn('bytesOf')(function* (
  request: Request,
  most: number,
): Effect.fn.Return<Uint8Array | Refusal, Trouble> {
  const tooLarge = (): Refusal => refuse('too_large', `This is larger than ${Math.ceil(most / 1024 / 1024)} MB`),
    said = Number(request.headers.get('content-length') ?? 0)
  if (said > most) return tooLarge()
  const parts: Uint8Array[] = [],
    reader = request.body?.getReader()
  let size = 0
  for (
    let part = yield* Effect.promise(() => reader?.read());
    part?.value !== undefined;
    part = yield* Effect.promise(() => reader?.read())
  ) {
    size += part.value.length
    if (size > most) {
      yield* Effect.promise(() => reader?.cancel())
      return tooLarge()
    }
    parts.push(part.value)
  }
  return Buffer.concat(parts)
})
export const jsonOf = Effect.fn('jsonOf')(function* (
  c: Context,
  most: number = limits.bytes.request,
): Effect.fn.Return<unknown, Trouble> {
  if (!(c.req.header('content-type') ?? '').toLowerCase().startsWith('application/json'))
    return refuse('invalid', 'Send JSON, with the content type application/json')
  const bytes = yield* bytesOf(c.req.raw, most)
  if (isRefusal(bytes)) return bytes
  return jsonFrom(bytes)
})
export const bodyAs = Effect.fn('bodyAs')(function* <T>(
  c: Context,
  schema: Schema.Codec<T, unknown>,
): Effect.fn.Return<T | Refusal, Trouble> {
  const raw = yield* jsonOf(c)
  if (isRefusal(raw)) return raw
  const read = readAs(schema, raw)
  return Result.isSuccess(read)
    ? read.success
    : refuse(
        'invalid',
        issuesIn(read.failure)
          .slice(0, 5)
          .map((i) => `${i.path.join('.')}: ${i.message}`)
          .join('. '),
      )
})
export const formOf = Effect.fn('formOf')(function* (
  c: Context,
): Effect.fn.Return<ReadonlyMap<string, string>, Trouble> {
  const bytes = yield* bytesOf(c.req.raw, limits.bytes.form)
  if (isRefusal(bytes)) return new Map()
  const fields = new Map(new URLSearchParams(Buffer.from(bytes).toString('utf8')))
  return [...fields].some((field) => hasZero(field.join(''))) ? new Map() : fields
})
