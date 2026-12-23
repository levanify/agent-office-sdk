import { isRefusal } from '@office/core'
import { expect, it } from 'vitest'
import { cellsIn, clashesIn, merges, openFiles, sheetWith } from './changed-in-office.ts'
import { emailOf, good, idIn, joins, numberIn, type Caller } from './test-office.ts'

const write = (cell: string, value: number) => ({ edit: 'setCells', at: 'Sheet1!' + cell, values: [[value]] })
const policy = (grants: readonly string[] | null) => ({ edit: 'rangePolicy', range: 'Sheet1!B1', grants })
const member = async (who: Caller) => good(await who.office.settings.me(who.key)).person.id
const revision = async (who: Caller, id: string) => numberIn(await who.read(id, { what: 'outline' }))
const current = async (who: Caller, id: string) => cellsIn(who, id, 'Sheet1!A1:B1')

it('P10 E09 keeps owner access changes out of a draft and refuses a stale base for subsequent draft writes [cap:SH-71] [cap:CMD-SPREADSHEET-RANGE-POLICY]', async () => {
  const files = await openFiles()
  try {
    const { boss, mia, acme } = files
    const id = await sheetWith(boss, 'Budget', [[1, 2]], acme.shared)
    await boss.edit(id, [policy([await member(mia)])])
    const change = await boss.tryEdit(id, [policy(null), write('B1', 10)], { draft: 'new' })
    expect(isRefusal(change) ? change.refused : 'draft').toBe('unsupported')
    const draft = idIn(await mia.edit(id, [write('B1', 12)], { draft: 'new' }), 'draft')
    await boss.edit(id, [policy([])])
    expect(await mia.tryEdit(id, [write('B1', 13)], { draft, baseRevision: 1 })).toHaveProperty(
      'refused',
      'changed_since',
    )
    expect(await mia.tryEdit(id, [write('B1', 14)], { draft: 'new', baseRevision: 2 })).toHaveProperty(
      'refused',
      'changed_since',
    )
    expect(await cellsIn(mia, id, 'Sheet1!B1', { draft })).toEqual([[12]])
    expect(await current(boss, id)).toEqual([[1, 2]])
  } finally {
    await files.close()
  }
}, 120000)
it('P10 E09 accepts two protected draft edits by the current writer and reuses the merge receipt [cap:SH-71] [cap:CMD-SPREADSHEET-RANGE-POLICY]', async () => {
  const files = await openFiles()
  try {
    const { boss, mia, acme } = files
    const id = await sheetWith(boss, 'Plan', [[1, 2]], acme.shared)
    await boss.edit(id, [policy([await member(mia)])])
    const draft = idIn(await mia.edit(id, [write('B1', 3), write('A1', 4)], { draft: 'new' }), 'draft')
    const input = { id, draft, baseRevision: 2, changeId: mia.changeId() }
    const saved = await mia.send('merge', input)
    expect(isRefusal(saved) ? saved.refused : saved['status']).toBe('merged')
    const { seen, ...receipt } = good(saved)
    const { seen: seenAgain, ...again } = good(await mia.send('merge', input))
    expect(again).toEqual(receipt)
    expect(seenAgain).not.toBe(seen)
    expect(await revision(boss, id)).toBe(3)
    expect(await current(boss, id)).toEqual([[4, 3]])
    await mia.do('undo', { of: [idIn(good(saved), 'change')] })
    expect(await current(boss, id)).toEqual([[1, 2]])
  } finally {
    await files.close()
  }
}, 120000)
it('P10 E09 refuses a merge and leaves both workbooks untouched when one grant is revoked [cap:SH-71] [cap:CMD-SPREADSHEET-RANGE-POLICY]', async () => {
  const files = await openFiles()
  try {
    const { boss, mia, acme } = files
    const first = await sheetWith(boss, 'First', [[1, 2]], acme.shared)
    const second = await sheetWith(boss, 'Second', [[3, 4]], acme.shared)
    await boss.edit(second, [policy([await member(mia)])])
    const draft = idIn(await mia.edit(first, [write('A1', 5)], { draft: 'new' }), 'draft')
    await mia.edit(second, [write('B1', 6)], { draft, baseRevision: 0 })
    await boss.edit(second, [policy([])])
    expect(await merges(mia, first, draft)).toHaveProperty('refused', 'not_allowed')
    expect([await revision(boss, first), await revision(boss, second)]).toEqual([1, 3])
    expect([await current(boss, first), await current(boss, second)]).toEqual([[[1, 2]], [[3, 4]]])
    await boss.edit(second, [policy([await member(mia)])])
    expect(await merges(mia, first, draft)).toHaveProperty('status', 'merged')
    expect([await current(boss, first), await current(boss, second)]).toEqual([[[5, 2]], [[3, 6]]])
  } finally {
    await files.close()
  }
}, 120000)
it('P10 E09 binds the protected file to its agreeing editor and verifies their current grant before either file is saved [cap:SH-71] [cap:CMD-SPREADSHEET-RANGE-POLICY]', async () => {
  const files = await openFiles()
  try {
    const { boss, mia, acme, office } = files
    const anna = await joins(office, acme, 'anna')
    const finance = good(await office.settings.addWorkspace(boss.key, 'Finance', 'UTC')).id
    const privateBook = await sheetWith(boss, 'Costs', [[1, 2]], finance)
    const shared = await sheetWith(boss, 'Totals', [[3, 4]], acme.shared)
    const grants = [await member(boss), await member(anna)]
    await boss.edit(privateBook, [policy(grants)])
    const draft = idIn(await boss.edit(privateBook, [write('B1', 5)], { draft: 'new' }), 'draft')
    await boss.edit(shared, [write('A1', 6)], { draft, baseRevision: 0 })
    const access = await boss.send('share', {
      id: privateBook,
      change: { kind: 'give', to: emailOf(acme, 'anna'), role: 'editor' },
      changeId: boss.changeId(),
    })
    good('status' in access && access['status'] === 'waiting_for_approval' ? await boss.approve(access) : access)
    await mia.edit(shared, [write('A1', 7)])
    expect(await merges(boss, shared, draft)).toHaveProperty('status', 'needs_review')
    await mia.do('decide', {
      id: draft,
      decisions: (await clashesIn(mia, shared, draft)).map((c) => ({ item: c.item, choice: 'draft' })),
    })
    expect(await merges(anna, privateBook, draft)).toHaveProperty('status', 'needs_review')
    await boss.edit(privateBook, [policy([await member(boss)])])
    expect(await merges(mia, shared, draft)).toHaveProperty('refused', 'not_allowed')
    expect([await current(boss, privateBook), await current(boss, shared)]).toEqual([[[1, 2]], [[7, 4]]])
    await boss.edit(privateBook, [policy(grants)])
    const done = await merges(mia, shared, draft)
    expect(isRefusal(done) ? done.refused : done['status']).toBe('merged')
    expect(JSON.stringify(done)).not.toContain(privateBook)
    expect([await current(boss, privateBook), await current(boss, shared)]).toEqual([[[1, 5]], [[6, 4]]])
  } finally {
    await files.close()
  }
}, 120000)

it('P10 E09 refuses the entire merge when an earlier edit of the same draft is unauthorized [cap:SH-71] [cap:CMD-SPREADSHEET-RANGE-POLICY]', async () => {
  const files = await openFiles()
  try {
    const { boss, mia, acme } = files
    const id = await sheetWith(boss, 'Plans', [[1, 2]], acme.shared)
    await boss.edit(id, [policy([await member(mia)])])
    const draft = idIn(await mia.edit(id, [write('B1', 3), write('A1', 4)], { draft: 'new' }), 'draft')
    await boss.edit(id, [policy([])])
    const answer = await merges(mia, id, draft)
    expect(isRefusal(answer) ? answer.refused : answer['status']).toBe('not_allowed')
    expect(await revision(boss, id)).toBe(3)
    expect(await current(boss, id)).toEqual([[1, 2]])
  } finally {
    await files.close()
  }
}, 120000)
