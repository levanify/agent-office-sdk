import { openPdf } from '@office/pdf'
import { pdfPages } from '@office/server'
import { expect, it } from 'vitest'
import { sent } from './changed-in-office.ts'
import { pdfPlace } from './pdf-edits.ts'
import { placedPdf } from './placed-pdf.cases.ts'
import { company, good, idIn, openOffice } from './test-office.ts'
it('L09 reports a single new PDF picture without claiming a text deletion and retains the other JPEG users [cap:PD-14] [cap:CMD-PDF-INSERT-IMAGE]', async () => {
  const { place, port } = await pdfPlace()
  const office = openOffice(place, { types: [pdfPages()], origin: 'http://127.0.0.1:' + port })
  try {
    await office.listen({ port })
    const { boss, shared } = await company(office, 'proof')
    const raw = placedPdf()
    const picture = good(good(openPdf(raw)).render({ page: 1 }))
      .media.values()
      .next().value?.bytes
    if (picture === undefined) throw Error('Missing JPEG')
    const id = idIn(
      await boss.do('create', { type: 'pdf', title: 'Page', in: shared, from: await sent(boss, 'Review.pdf', raw) }),
    )
    const image = { edit: 'insertImage', id: 'i_New', page: 2, box: { x: 120, y: 5, width: 24, height: 32 } }
    const pending = await boss.do('upload', { name: 'Expired.jpg', size: picture.length })
    await place.database.ask("update upload set ends_at = now() - interval '1 minute' where id = $1", [
      idIn(pending, 'uploadId'),
    ])
    const late = await fetch(idIn(pending, 'url'), {
      method: 'PUT',
      headers: { 'content-type': 'application/octet-stream' },
      body: new Uint8Array(picture),
    })
    expect(late.ok).toBe(false)
    expect(await boss.tryEdit(id, [{ ...image, asset: idIn(pending, 'uploadId') }])).toHaveProperty(
      'refused',
      'deleted',
    )
    const result = await boss.edit(id, [{ ...image, asset: await sent(boss, 'Photo.jpg', picture) }])
    expect(result['changes']).toMatchObject([{ place: 'page 2', text: 'i_New at 120, 5 · 24 × 32 pt · 0°' }])
    await boss.do('undo', { of: [idIn(result, 'change')] })
    const download = await boss.do('download', { id, format: 'pdf' })
    const saved = Buffer.from(await (await fetch(idIn(download, 'url'))).arrayBuffer())
    expect(good(openPdf(saved)).images()).toEqual(good(openPdf(raw)).images())
    expect(saved.toString('latin1').match(/\/Subtype \/Image\b/g)).toHaveLength(1)
    expect(saved.includes(Buffer.from(picture))).toBe(true)
  } finally {
    await office.close()
    await place.drop()
  }
}, 120000)
