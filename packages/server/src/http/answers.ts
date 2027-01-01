import { isRefusal, issuesIn, readAs, refuse, type Refusal } from '@office/core'
import type { Ask } from '@agent-kit/product/effect'
import { Effect, Result, type Schema } from 'effect'
import { jsonFrom } from '../access/json-from.ts'
import { limits } from '../access/limits.data.ts'
import { answerOf } from '../store/db/running.ts'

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
type Headers_ = Readonly<Record<string, string>>
export const json = (value: unknown, status: number = 200, headers: Headers_ = {}): Response =>
  new Response(JSON.stringify(value), { status, headers: { 'content-type': 'application/json', ...headers } })
export function refused(no: Refusal, status: Status = statusOf(no.refused), headers: Headers_ = {}): Response {
  const wait = no.tryAgainIn ?? (no.refused === 'too_many' ? 60 : undefined)
  return json({ error: { refused: no.refused, message: no.message } }, status, {
    ...(wait === undefined ? {} : { 'retry-after': String(wait) }),
    ...headers,
  })
}
export const hasZero = (text: string): boolean => text.includes('\0')
export const answered = (value: unknown, headers: Headers_ = {}): Response =>
  isRefusal(value) ? refused(value) : json(value === true ? { status: 'done' } : value, 200, headers)
export const bytesAnswered = (bytes: Uint8Array, headers: Headers_): Response =>
  new Response(new Uint8Array(bytes), { headers })
export const goesTo = (address: string): Response => new Response(null, { status: 303, headers: { location: address } })

export const bytesOf = Effect.fn('bytesOf')(function* (
  request: Request,
  most: number,
): Effect.fn.Return<Uint8Array | Refusal> {
  const tooLarge = (): Refusal => refuse('too_large', `This is larger than ${Math.ceil(most / 1024 / 1024)} MB`),
    said = Number(request.headers.get('content-length') ?? 0)
  if (said > most) return tooLarge()
  const parts: Uint8Array[] = [],
    reader = request.body?.getReader()
  if (reader === undefined) return Buffer.alloc(0)
  const next = answerOf(() => reader.read())
  let size = 0
  for (let part = yield* next; part.value !== undefined; part = yield* next) {
    size += part.value.length
    if (size > most) {
      yield* answerOf(() => reader.cancel())
      return tooLarge()
    }
    parts.push(part.value)
  }
  return Buffer.concat(parts)
})
export const jsonOf = Effect.fn('jsonOf')(function* (
  ask: Ask,
  most: number = limits.bytes.request,
): Effect.fn.Return<unknown> {
  if (!(ask.header('content-type') ?? '').toLowerCase().startsWith('application/json'))
    return refuse('invalid', 'Send JSON, with the content type application/json')
  const bytes = yield* bytesOf(ask.request, most)
  if (isRefusal(bytes)) return bytes
  return jsonFrom(bytes)
})
export const bodyAs = Effect.fn('bodyAs')(function* <T>(
  ask: Ask,
  schema: Schema.Codec<T, unknown>,
): Effect.fn.Return<T | Refusal> {
  const raw = yield* jsonOf(ask)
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
export const formOf = Effect.fn('formOf')(function* (ask: Ask): Effect.fn.Return<ReadonlyMap<string, string>> {
  const bytes = yield* bytesOf(ask.request, limits.bytes.form)
  if (isRefusal(bytes)) return new Map()
  const fields = new Map(new URLSearchParams(Buffer.from(bytes).toString('utf8')))
  return [...fields].some((field) => hasZero(field.join(''))) ? new Map() : fields
})
