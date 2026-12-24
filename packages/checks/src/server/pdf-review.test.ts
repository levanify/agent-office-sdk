import { pdfPages } from '@office/server'
import { expect, it } from 'vitest'
import { sent } from './changed-in-office.ts'
import { notes } from './notes-served.ts'
import { placedPdf } from './placed-pdf.cases.ts'
import { company, idIn, makePlace, openOffice } from './test-office.ts'

it('F11 keeps PDF exports outside stale spreadsheet reviews [cap:WORK-R1]', async () => {
  const place = await makePlace(),
    first = openOffice(place),
    { port } = await first.listen({ port: 0 })
  await first.close()
  const office = openOffice(place, { types: [pdfPages(), notes], origin: 'http://127.0.0.1:' + port })
  try {
    await office.listen({ port })
    const { boss } = await company(office, 'acme'),
      from = await sent(boss, 'Pages.pdf', placedPdf())
    const ask = { id: idIn(await boss.do('create', { type: 'pdf', title: 'Pages', from })), format: 'pdf' }
    const answer = await boss.send('download', ask)
    expect(answer).toMatchObject({ status: 'ready', notCurrent: [] })
    for (const field of ['next', 'warningCount', 'confirmableCount', 'listUrl'])
      expect(answer).not.toHaveProperty(field)
    expect(await boss.send('download', { ...ask, after: 'review_expired:1' })).toMatchObject({
      refused: 'changed_since',
    })
    expect(await boss.send('download', { ...ask, toRefresh: true })).toMatchObject({ refused: 'invalid' })
  } finally {
    await office.close()
    await place.drop()
  }
}, 120_000)
