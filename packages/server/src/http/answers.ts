import { isRefusal, refuse, type Refusal } from '@office/core'
import type { Context } from 'hono'
import { z } from 'zod'

type Status = 200 | 201 | 400 | 401 | 403 | 404 | 409 | 410 | 413 | 422 | 429 | 500 | 503
const statuses: ReadonlyMap<string, Status> = new Map([
  ['no_session', 401], ['not_allowed', 403], ['not_found', 404], ['invalid', 400], ['unsupported', 422], ['deleted', 410], ['too_many', 429], ['too_large', 413], ['server', 500], ['again', 503],
  ['changed_since', 409], ['locked', 409], ['request_closed', 409], ['went_back', 409], ['moved', 409],
])
export const statusOf = (refused: string): Status => statuses.get(refused) ?? 400
export const refused = (c: Context, no: Refusal): Response => c.json({ error: { refused: no.refused, message: no.message } }, statusOf(no.refused))
export const answered = (c: Context, value: unknown): Response => (isRefusal(value) ? refused(c, value) : c.json(value === true ? { status: 'done' } : value))

export async function bytesOf(request: Request, most: number): Promise<Uint8Array | Refusal> {
  const tooLarge = (): Refusal => refuse('too_large', `This is larger than ${Math.ceil(most / 1024 / 1024)} MB`), said = Number(request.headers.get('content-length') ?? 0)
  if (said > most) return tooLarge()
  const parts: Uint8Array[] = [], reader = request.body?.getReader()
  let size = 0
  for (let part = await reader?.read(); part?.value !== undefined; part = await reader?.read()) {
    size += part.value.length
    if (size > most) { await reader?.cancel(); return tooLarge() }
    parts.push(part.value)
  }
  return Buffer.concat(parts)
}
const Json = z.unknown()
export const mostJson = 8 * 1024 * 1024
export async function jsonOf(c: Context, most = mostJson): Promise<unknown> {
  if (!(c.req.header('content-type') ?? '').toLowerCase().startsWith('application/json')) return refuse('invalid', 'Send JSON, with the content type application/json')
  const bytes = await bytesOf(c.req.raw, most)
  if (isRefusal(bytes)) return bytes
  try { return Json.parse(JSON.parse(Buffer.from(bytes).toString('utf8'))) } catch (error) {
    if (error instanceof SyntaxError) return refuse('invalid', 'This is not JSON')
    throw error
  }
}
export async function readAs<T>(c: Context, schema: z.ZodType<T>): Promise<T | Refusal> {
  const raw = await jsonOf(c)
  if (isRefusal(raw)) return raw
  const read = schema.safeParse(raw)
  return read.success ? read.data : refuse('invalid', read.error.issues.slice(0, 5).map((i) => `${i.path.join('.')}: ${i.message}`).join('. '))
}
export async function formOf(c: Context): Promise<ReadonlyMap<string, string>> {
  const bytes = await bytesOf(c.req.raw, 64 * 1024)
  return isRefusal(bytes) ? new Map() : new Map(new URLSearchParams(Buffer.from(bytes).toString('utf8')))
}
