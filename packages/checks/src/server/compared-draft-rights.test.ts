import { isRefusal } from '@office/core'
import { expect, it } from 'vitest'
import { merges, openFiles, sheetWith } from './changed-in-office.ts'
import { good, idIn, numberIn, type Caller } from './test-office.ts'

const policy = (grants: readonly string[]) => ({ edit: 'rangePolicy', range: 'Sheet1!B1', grants })
const member = async (who: Caller) => good(await who.office.settings.me(who.key)).person.id
const look = (cell: string) => ({ edit: 'setStyle', range: 'Sheet1!' + cell, numberFormat: '0.0%' })

it('E09 P10 compares two format changes in a draft and merges them for the person with the right to the cell [cap:WORK-R3]', async () => {
  const files = await openFiles()
  try {
    const { boss, mia, acme } = files
    const id = await sheetWith(boss, 'Shares', [[0.25, 0.125]], acme.shared)
    await boss.edit(id, [policy([await member(mia)])])
    const draft = idIn(await mia.edit(id, [look('B1'), look('A1')], { draft: 'new' }), 'draft')
    const compared = JSON.stringify((await mia.do('fetch', { id, what: 'comparison', draft }))['differences'])
    expect(compared).toContain('12.5%')
    expect(compared).toContain('25.0%')
    const merged = await merges(mia, id, draft)
    expect(isRefusal(merged) ? merged.refused : merged['status']).toBe('merged')
    expect(numberIn(await boss.read(id, { what: 'outline' }))).toBe(3)
  } finally {
    await files.close()
  }
}, 120000)
