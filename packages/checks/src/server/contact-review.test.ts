import { contactTables } from '@office/server'
import { expect, it } from 'vitest'
import { notes } from './notes-served.ts'
import { company, idIn, makePlace, openOffice } from './test-office.ts'

it('F11 keeps contact exports outside stale spreadsheet reviews [cap:WORK-R1] [cap:RT-01]', async () => {
  const place = await makePlace()
  const office = openOffice(place, { types: [contactTables(), notes] })
  try {
    const { boss } = await company(office, 'acme')
    const id = idIn(await boss.do('create', { type: 'records', title: 'People' }))
    const ask = { id, format: 'records' }
    const answer = await boss.send('download', ask)
    expect(answer).toMatchObject({ status: 'ready', revision: 0, notCurrent: [] })
    for (const field of ['next', 'warningCount', 'confirmableCount', 'listUrl'])
      expect(answer).not.toHaveProperty(field)
    expect(await boss.send('download', { ...ask, after: 'review_expired:1' })).toMatchObject({
      refused: 'changed_since',
    })
    expect(await boss.send('download', { ...ask, toRefresh: true })).toMatchObject({ refused: 'invalid' })
    expect(await boss.send('download', { ...ask, id: await boss.note('Memo', []) })).toMatchObject({
      refused: 'invalid',
    })
    expect(await boss.send('download', { id, format: 'office' })).toMatchObject({ refused: 'unsupported' })
  } finally {
    await office.close()
    await place.drop()
  }
}, 120_000)
