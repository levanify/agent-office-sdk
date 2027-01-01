import { pdfPages } from '@office/server'
import { mixedPdf } from './mixed-pdf.cases.ts'
import { taking, isRefusal } from '@office/core'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { good } from './test-office.ts'
import { installedPdf, pdfHttp, pdfMcp, type Trial } from './pdf-service.ts'

const example = taking({
  what: Schema.Literal('picture'),
  place: Schema.String.check(Schema.isStartingWith('pdf.thumbnails ')),
})
const preview = (page: number, size: number) => 'pdf.thumbnails ' + JSON.stringify({ page, size })
function size(picture: string | undefined) {
  const bytes = Buffer.from(Schema.decodeUnknownSync(Schema.String)(picture), 'base64')
  expect(bytes.subarray(1, 4).toString()).toBe('PNG')
  return [bytes.readUInt32BE(16), bytes.readUInt32BE(20)]
}

async function compare({ id, reader, outsider, restart, record }: Trial) {
  const outline = good(await reader.act('fetch', { id, what: 'outline' }))
  const note = outline.notes?.find((text) => text.includes('pdf.thumbnails'))
  expect(typeof note).toBe('string')
  const text = Schema.decodeUnknownSync(Schema.String)(note)
  const demo = Schema.decodeUnknownSync(example)(JSON.parse(text.slice(text.indexOf('{'))))
  const image = good(await reader.act('fetch', { id, ...demo }))
  record('execute discovered preview', [35, 90], size(image.picture))
  const second = { id, what: 'picture', place: preview(2, 81) } as const
  const [ordered, other] = await Promise.all([
    reader.act('fetch', { id, what: 'picture', places: [second.place, demo.place] }),
    reader.act('fetch', second),
  ])
  const pages = good(ordered).pictures
  const scan = good(other).picture
  record(
    'concurrent sizes and order',
    [[81, 41], [35, 90], true, true],
    [
      size(pages?.[0]?.picture),
      size(pages?.[1]?.picture),
      pages?.[0]?.picture === scan,
      pages?.[1]?.picture === image.picture,
    ],
  )
  const read = good(await reader.act('fetch', { id, what: 'object', place: demo.place }))
  record(
    'inspect rotated thumbnail',
    [1, 35, 90, [0, 0.5, 0.5, 0, -10, -5]],
    read.objects?.map(({ pdf }) => [pdf?.page, pdf?.width, pdf?.height, pdf?.matrix])[0],
  )
  for (const place of [
    preview(2, 0),
    preview(2, 513),
    preview(2, 1.5),
    preview(3, 90),
    'pdf.thumbnails {"page":1,"size":80,"other":true}',
  ]) {
    const failed = await reader.act('fetch', { ...second, place })
    record('invalid ' + place, 'invalid', isRefusal(failed) ? failed.refused : 'accepted')
  }
  const denied = await outsider.act('fetch', second)
  record('cross tenant', 'not_found', isRefusal(denied) ? denied.refused : 'allowed')
  const back = await restart()
  const again = good(await back.act('fetch', second))
  record('preview after restart', [0, true], [again.revision, again.picture === scan])
  const link = good(await back.act('download', { id, format: 'png', place: second.place }))
  const download = await fetch(Schema.decodeUnknownSync(Schema.String)(link.url))
  record('viewer downloaded same preview', true, Buffer.from(await download.arrayBuffer()).toString('base64') === scan)
}

it('L09 discovers bounded PDF previews with the installed action client [cap:PD-02]', async () => {
  expect(await installedPdf(compare)).toHaveLength(11)
}, 120_000)
it('L09 compares authorized PDF preview order, sizing, retry and download on HTTP and MCP [cap:PD-02]', async () => {
  expect(await pdfHttp(compare)).toEqual(await pdfMcp(compare))
}, 120_000)

it('L09 serves only the selected scan through the PDF preview provider [cap:PD-02]', () => {
  const open = pdfPages().open(mixedPdf())
  const scan = open.pages(preview(2, 81), 'Proof')
  expect(scan).toMatchObject({ count: 1 })
  if (isRefusal(scan)) throw Error(scan.message)
  expect(scan.page(0)).toMatchObject({ sourceNumber: 2, width: 40.5, height: 20.25 })
  expect(scan.page(1)).toBeUndefined()
})
