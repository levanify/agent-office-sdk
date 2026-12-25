import { mkdir, stat, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { type Office } from '@office/server'
import { makePlace, startAt } from './test-office.ts'

it('V01 honors a cached asset validator and serves the requested bytes on the Bun listener [cap:WORK-H4]', async () => {
  const place = await makePlace()
  let server: Office | undefined
  try {
    await mkdir(join(place.folder, 'assets'))
    await writeFile(join(place.folder, 'assets/app.js'), 'let a = 12')
    const { office } = await startAt(place, {
      address: 'http://127.0.0.1',
      port: 0,
      appFolder: place.folder,
      files: join(place.folder, 'files'),
      record: join(place.folder, 'record'),
      server: 'asset verification',
    })
    server = office
    const { port } = await office.listen({ port: 0 })
    const url = 'http://127.0.0.1:' + String(port)
    const read = (headers: Record<string, string>) => fetch(url + '/assets/app.js', { headers })
    const full = await read({})
    expect(await full.text()).toBe('let a = 12')
    expect(full.headers.get('cache-control')).toBe('public, max-age=31536000, immutable')
    const date = full.headers.get('last-modified') ?? ''
    expect(Number.isFinite(Date.parse(date))).toBe(true)
    const stale = await read({ range: 'bytes=4-6', 'if-range': 'Thu, 01 Jan 1970 00:00:00 GMT' })
    expect([stale.status, await stale.text()]).toEqual([200, 'let a = 12'])
    expect(full.headers.get('accept-ranges')).toBe('bytes')
    const part = await read({ range: 'bytes=4-6', 'if-range': date })
    expect([part.status, part.headers.get('content-range'), await part.text()]).toEqual([206, 'bytes 4-6/10', 'a ='])
    const last = await read({ range: 'bytes=-2' })
    expect([last.status, await last.text()]).toEqual([206, '12'])
    const outside = await read({ range: 'bytes=10-' })
    expect([outside.status, outside.headers.get('content-range'), await outside.text()]).toEqual([
      416,
      'bytes */10',
      '',
    ])
    const { size } = await stat(new URL('../../../draw/fonts/Caladea-Regular.ttf', import.meta.url))
    const font = await fetch(url + '/fonts/Caladea-Regular.ttf', { method: 'HEAD' })
    expect([
      font.status,
      font.headers.get('cache-control'),
      font.headers.get('content-length'),
      await font.text(),
    ]).toEqual([200, 'public, max-age=86400', String(size), ''])
    expect((await fetch(url + '/assets/absent.js')).status).toBe(404)
  } finally {
    await server?.close()
    await place.drop()
  }
}, 60_000)
