import { createHash, createHmac } from 'node:crypto'
import { scheduler } from 'node:timers/promises'

export interface BucketAt {
  readonly bucket: string
  readonly endpoint: string
  readonly region: string
  readonly accessKeyId: string
  readonly secretAccessKey: string
}
export interface Bucket {
  readonly name: string
  readonly read: (key: string) => Promise<Uint8Array | undefined>
  readonly write: (key: string, bytes: Uint8Array | string) => Promise<void>
  readonly remove: (key: string) => Promise<void>
  readonly list: (prefix: string, after?: string) => AsyncIterable<{ readonly key: string; readonly at: Date }>
}
export class BucketRefused extends Error {
  readonly mayPass: boolean
  constructor(says: string, status: number, cause?: unknown) {
    super(says, { cause })
    this.mayPass = status === 408 || status === 429 || status >= 500
  }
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

export function openBucket({ bucket, endpoint, ...keys }: BucketAt): Bucket {
  const home = `${endpoint.replace(/\/+$/, '')}/${escaped(bucket)}`
  const noAnswer = (method: string, cause: unknown): BucketRefused =>
    new BucketRefused(`The bucket ${bucket} did not answer ${method}`, 503, cause)
  const once = (method: string, url: URL, bytes: Uint8Array<ArrayBuffer>): Promise<Response> =>
    fetch(url, {
      method,
      headers: signed(keys, { method, url, print: printOf(bytes), now: new Date() }),
      signal: AbortSignal.timeout(longest),
      redirect: 'manual',
      ...(method === 'PUT' ? { body: bytes } : {}),
    }).catch((error: unknown) => {
      throw noAnswer(method, error)
    })
  const answered = async (
    method: string,
    url: URL,
    bytes: Uint8Array<ArrayBuffer>,
  ): Promise<Uint8Array | undefined> => {
    const reply = await once(method, url, bytes),
      its = new Uint8Array(
        await reply.arrayBuffer().catch((error: unknown) => {
          throw noAnswer(method, error)
        }),
      )
    if (reply.ok) return its
    const code = within(Buffer.from(its).toString('utf8'), 'Code') ?? ''
    if (reply.status === 404 && code !== 'NoSuchBucket') return undefined
    throw new BucketRefused(`The bucket ${bucket} answered ${method} with ${reply.status} ${code}`.trim(), reply.status)
  }
  const send = async (
    method: 'GET' | 'PUT' | 'DELETE',
    path: string,
    given: Uint8Array | string = '',
    [pause, ...later]: readonly number[] = pausesBetweenTries,
  ): Promise<Uint8Array | undefined> => {
    try {
      return await answered(method, new URL(home + path), new Uint8Array(Buffer.from(given)))
    } catch (error) {
      if (error instanceof BucketRefused && error.mayPass && pause !== undefined) {
        await scheduler.wait(pause)
        return send(method, path, given, later)
      }
      throw error
    }
  }
  const at = (key: string): string => `/${key.split('/').map(escaped).join('/')}`
  return {
    name: bucket,
    read: (key) => send('GET', at(key)),
    write: async (key, bytes) => {
      if ((await send('PUT', at(key), bytes)) === undefined)
        throw new BucketRefused(`The bucket ${bucket} did not take ${key}`, 404)
    },
    remove: async (key) => {
      await send('DELETE', at(key))
    },
    list: async function* (prefix, after = '') {
      for (let last = after, isCut = true; isCut;) {
        const before = last,
          page = Buffer.from(
            (await send(
              'GET',
              `?list-type=2&prefix=${escaped(prefix)}${last === '' ? '' : `&start-after=${escaped(last)}`}`,
            )) ?? '',
          ).toString('utf8')
        for (const [, its = ''] of page.matchAll(/<Contents>(.*?)<\/Contents>/gs)) {
          last = within(its, 'Key') ?? last
          yield { key: last, at: new Date(within(its, 'LastModified') ?? 0) }
        }
        isCut = last !== before && within(page, 'IsTruncated') === 'true'
      }
    },
  }
}
