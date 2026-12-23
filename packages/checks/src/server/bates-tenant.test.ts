import { pdfPlace } from './pdf-edits.ts'
import { isRefusal } from '@office/core'
import { pdfPages } from '@office/server'
import { expect, it } from 'vitest'
import { placedPdf } from './placed-pdf.cases.ts'
import { sent } from './changed-in-office.ts'
import { company, idIn, openOffice, type Caller } from './test-office.ts'

it('L09 keeps imported PDF Bates labels separate between organisations and rolls back a colliding import [cap:PD-28] [cap:CMD-PDF-BATES]', async () => {
  const { place, port } = await pdfPlace()
  const office = openOffice(place, { types: [pdfPages()], origin: 'http://127.0.0.1:' + port })
  await office.listen({ port })
  try {
    const owner = (await company(office, 'first')).boss
    const peer = (await company(office, 'other')).boss
    const create = async (who: Caller, title: string, bytes: Buffer) =>
      who.send('create', {
        type: 'pdf',
        title,
        asNew: true,
        from: await sent(who, title + '.pdf', bytes),
        changeId: who.changeId(),
      })
    const fresh = await create(owner, 'Incoming', placedPdf())
    if (isRefusal(fresh)) throw Error(fresh.message)
    const id = idIn(fresh)
    await owner.edit(id, [{ edit: 'bates', pages: 'all', prefix: 'DOC-', start: 9, padding: 4 }])
    const reply = await owner.do('download', { id, format: 'pdf' })
    const downloaded = await fetch(idIn(reply, 'url'))
    expect(downloaded.status).toBe(200)
    const exported = Buffer.from(await downloaded.arrayBuffer())
    expect(await create(owner, 'Duplicate', exported)).toHaveProperty('refused', 'changed_since')
    const second = await create(peer, 'Copy', exported)
    if (isRefusal(second)) throw Error(second.message)
    const read = await peer.read(idIn(second), { what: 'object', place: 'pdf.pages' })
    expect(read).toMatchObject({
      objects: [{ pdf: { arrangement: { bates: 'DOC-0009' } } }, { pdf: { arrangement: { bates: 'DOC-0010' } } }],
    })
    expect(await create(peer, 'Duplicate', exported)).toHaveProperty('refused', 'changed_since')
  } finally {
    await office.close()
    await place.drop()
  }
}, 90000)
