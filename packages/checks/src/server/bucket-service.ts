import { createHash, randomUUID } from 'node:crypto'
import type { BucketAt } from '@office/server'

interface Stored {
  readonly bytes: Uint8Array<ArrayBuffer>
  readonly at: Date
}
type Fault = 503 | 403
export interface BucketService {
  readonly at: BucketAt
  readonly has: () => readonly string[]
  readonly loses: (key: string) => () => void
  readonly takesAsked: () => readonly string[]
  readonly fails: (...faults: readonly Fault[]) => void
  readonly stop: () => Promise<void>
}
const keysOnOnePage = 3
const refusal = (status: number, code: string): Response =>
  new Response(`<?xml version="1.0"?><Error><Code>${code}</Code></Error>`, { status })
const inXml = (text: string): string => text.replaceAll('&', '&amp;').replaceAll("'", '&apos;')

export function bucketService(): BucketService {
  const objects = new Map<string, Stored>(),
    asked: string[] = [],
    faults: Fault[] = [],
    bucket = `office-${randomUUID().slice(0, 8)}`,
    accessKeyId = 'only-for-tests'
  const pageOf = (asks: URLSearchParams): Response => {
    const prefix = asks.get('prefix') ?? '',
      after = asks.get('start-after') ?? '',
      all = [...objects]
        .filter(([key]) => key.startsWith(prefix) && key > after)
        .toSorted(([a], [b]) => (a < b ? -1 : 1))
    const contents = all
      .slice(0, keysOnOnePage)
      .map(
        ([key, { at }]) =>
          `<Contents><Key>${inXml(key)}</Key><LastModified>${at.toISOString()}</LastModified></Contents>`,
      )
    return new Response(
      `<ListBucketResult><IsTruncated>${String(all.length > keysOnOnePage)}</IsTruncated>${contents.join('')}</ListBucketResult>`,
    )
  }
  const service = Bun.serve({
    hostname: '127.0.0.1',
    port: 0,
    async fetch(request) {
      const url = new URL(request.url),
        key = decodeURIComponent(url.pathname.slice(bucket.length + 2)),
        bytes = new Uint8Array(await request.arrayBuffer())
      asked.push(`${request.method} ${key}`)
      const fault = faults.shift()
      if (fault !== undefined) return refusal(fault, fault === 403 ? 'AccessDenied' : 'SlowDown')
      if (!(request.headers.get('authorization') ?? '').includes(`Credential=${accessKeyId}/`))
        return refusal(403, 'InvalidAccessKeyId')
      if (request.headers.get('x-amz-content-sha256') !== createHash('sha256').update(bytes).digest('hex'))
        return refusal(400, 'XAmzContentSHA256Mismatch')
      if (!url.pathname.startsWith(`/${bucket}`)) return refusal(404, 'NoSuchBucket')
      if (key === '') return pageOf(url.searchParams)
      if (request.method === 'PUT') objects.set(key, { bytes, at: new Date() })
      if (request.method === 'DELETE') objects.delete(key)
      const found = objects.get(key)
      if (request.method !== 'GET') return new Response(null, { status: request.method === 'PUT' ? 200 : 204 })
      return found === undefined ? refusal(404, 'NoSuchKey') : new Response(found.bytes)
    },
  })
  return {
    at: {
      bucket,
      endpoint: service.url.origin,
      region: 'auto',
      accessKeyId,
      secretAccessKey: 'only-for-tests',
    },
    has: () => [...objects.keys()].toSorted(),
    loses: (key) => {
      const its = objects.get(key)
      objects.delete(key)
      return () => {
        if (its !== undefined) objects.set(key, its)
      }
    },
    takesAsked: () => asked.splice(0),
    fails: (...more) => {
      faults.push(...more)
    },
    stop: () => service.stop(true),
  }
}
