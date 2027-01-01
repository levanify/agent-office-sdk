import { DateTime, Effect, Option, Stream } from 'effect'
import { BucketRefused, mayPass } from './trouble.ts'
import { createHash, createHmac } from 'node:crypto'

export interface BucketAt {
  readonly bucket: string
  readonly endpoint: string
  readonly region: string
  readonly accessKeyId: string
  readonly secretAccessKey: string
}
export interface Listed {
  readonly key: string
  readonly at: Date
}
export interface Bucket {
  readonly name: string
  readonly read: (key: string) => Effect.Effect<Uint8Array | undefined, BucketRefused>
  readonly write: (key: string, bytes: Uint8Array | string) => Effect.Effect<void, BucketRefused>
  readonly remove: (key: string) => Effect.Effect<void, BucketRefused>
  readonly list: (prefix: string, after?: string) => Stream.Stream<Listed, BucketRefused>
}
const printOf = (bytes: Uint8Array | string): string => createHash('sha256').update(bytes).digest('hex')
const escaped = (text: string): string =>
  encodeURIComponent(text).replace(/[!'()*]/g, (one) => `%${one.charCodeAt(0).toString(16).toUpperCase()}`)
const pausesBetweenTries = [200, 1_000, 4_000] as const,
  longest = 60_000

export function signed(
  { region, accessKeyId, secretAccessKey }: Omit<BucketAt, 'bucket' | 'endpoint'>,
  {
    method,
    url,
    print,
    now,
  }: { readonly method: string; readonly url: URL; readonly print: string; readonly now: Date },
): Readonly<Record<string, string>> {
  const time = now.toISOString().replace(/[-:]|\.\d{3}/g, ''),
    scope = `${time.slice(0, 8)}/${region}/s3/aws4_request`,
    names = 'host;x-amz-content-sha256;x-amz-date',
    asked = `${method}\n${url.pathname}\n${url.search.slice(1)}\nhost:${url.host}\nx-amz-content-sha256:${print}\nx-amz-date:${time}\n\n${names}\n${print}`,
    key = scope
      .split('/')
      .reduce<Buffer>(
        (before, part) => createHmac('sha256', before).update(part).digest(),
        Buffer.from(`AWS4${secretAccessKey}`),
      ),
    signature = createHmac('sha256', key)
      .update(`AWS4-HMAC-SHA256\n${time}\n${scope}\n${printOf(asked)}`)
      .digest('hex')
  return {
    'x-amz-content-sha256': print,
    'x-amz-date': time,
    authorization: `AWS4-HMAC-SHA256 Credential=${accessKeyId}/${scope},SignedHeaders=${names},Signature=${signature}`,
  }
}

const letters: ReadonlyMap<string, string> = new Map([
  ['amp', '&'],
  ['lt', '<'],
  ['gt', '>'],
  ['quot', '"'],
  ['apos', "'"],
])
const within = (xml: string, tag: string): string | undefined =>
  new RegExp(`<${tag}>([^<]*)</${tag}>`)
    .exec(xml)?.[1]
    ?.replace(/&(\w+);/g, (whole, name: string) => letters.get(name) ?? whole)
const neverOld = 8_640_000_000_000_000
const timeIn = (text: string | undefined): Date =>
  DateTime.toDateUtc(Option.getOrElse(DateTime.make(text ?? 0), () => DateTime.makeUnsafe(neverOld)))

export function openBucket({ bucket, endpoint, ...keys }: BucketAt): Bucket {
  const home = `${endpoint.replace(/\/$/, '')}/${escaped(bucket)}`
  const noAnswer = (method: string, cause: unknown): BucketRefused =>
    new BucketRefused({ message: `The bucket ${bucket} did not answer ${method}`, status: 503, cause })
  const answered = Effect.fn('bucket.answered')(function* (
    method: string,
    url: URL,
    bytes: Uint8Array<ArrayBuffer>,
  ): Effect.fn.Return<Uint8Array | undefined, BucketRefused> {
    const failed = (cause: unknown): BucketRefused => noAnswer(method, cause)
    const now = yield* DateTime.nowAsDate
    const reply = yield* Effect.tryPromise({
      try: (left) =>
        fetch(url, {
          method,
          headers: signed(keys, { method, url, print: printOf(bytes), now }),
          signal: AbortSignal.any([left, AbortSignal.timeout(longest)]),
          redirect: 'manual',
          ...(method === 'PUT' ? { body: bytes } : {}),
        }),
      catch: failed,
    })
    const its = new Uint8Array(yield* Effect.tryPromise({ try: () => reply.arrayBuffer(), catch: failed }))
    if (reply.ok) return its
    const code = within(Buffer.from(its).toString('utf8'), 'Code') ?? ''
    if (reply.status === 404 && code !== 'NoSuchBucket') return undefined
    return yield* new BucketRefused({
      message: `The bucket ${bucket} answered ${method} with ${reply.status} ${code}`.trim(),
      status: reply.status,
    })
  })
  const send = (
    method: 'GET' | 'PUT' | 'DELETE',
    path: string,
    given: Uint8Array | string = '',
    [pause, ...later]: readonly number[] = pausesBetweenTries,
  ): Effect.Effect<Uint8Array | undefined, BucketRefused> =>
    Effect.suspend(() => answered(method, new URL(home + path), new Uint8Array(Buffer.from(given)))).pipe(
      Effect.catchTag('BucketRefused', (error) =>
        mayPass(error) && pause !== undefined
          ? Effect.andThen(Effect.sleep(pause), send(method, path, given, later))
          : Effect.fail(error),
      ),
    )
  const at = (key: string): string => `/${key.split('/').map(escaped).join('/')}`
  return {
    name: bucket,
    read: (key) => send('GET', at(key)),
    write: (key, bytes) =>
      Effect.flatMap(send('PUT', at(key), bytes), (its) =>
        its === undefined
          ? Effect.fail(new BucketRefused({ message: `The bucket ${bucket} did not take ${key}`, status: 404 }))
          : Effect.void,
      ),
    remove: (key) => Effect.asVoid(send('DELETE', at(key))),
    list: (prefix, after = '') =>
      Stream.paginate(after, (before) =>
        Effect.map(
          send(
            'GET',
            `?list-type=2&prefix=${escaped(prefix)}${before === '' ? '' : `&start-after=${escaped(before)}`}`,
          ),
          (bytes) => {
            const page = Buffer.from(bytes ?? '').toString('utf8'),
              all: Listed[] = []
            for (const [, its = ''] of page.matchAll(/<Contents>(.*?)<\/Contents>/gs))
              all.push({
                key: within(its, 'Key') ?? all.at(-1)?.key ?? before,
                at: timeIn(within(its, 'LastModified')),
              })
            const last = all.at(-1)?.key ?? before,
              isCut = last !== before && within(page, 'IsTruncated') === 'true'
            return [all, isCut ? Option.some(last) : Option.none()] as const
          },
        ),
      ),
  }
}
