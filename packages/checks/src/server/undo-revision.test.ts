import { expect, it } from 'vitest'
import { company, idIn, joins, makePlace, numberIn, openOffice } from './test-office.ts'

it('E08 returns the final saved revision only for one file across undo, retry and redo [cap:ACTION-UNDO]', async () => {
  const place = await makePlace(),
    office = openOffice(place)
  try {
    const team = await company(office, 'office')
    const { boss } = team
    const id = await boss.note('Draft', ['alpha', 'beta'], team.shared)
    const other = await boss.note('Second', ['initial'], team.shared)
    const reader = await joins(office, team, 'reader', 'viewer')
    const update = async (file: string, at: string, text: string) =>
      idIn(await boss.edit(file, [{ edit: 'setLine', at, to: { text } }]), 'change')
    const of = [await update(id, 'L1', 'one'), await update(id, 'L2', 'two')]
    const before = numberIn(await boss.read(id))
    const denied = await reader.send('undo', { of, changeId: reader.changeId() })
    expect(denied).toMatchObject({ refused: 'not_allowed' })
    expect(denied).not.toHaveProperty('revision')
    const request = { of, changeId: boss.changeId() }
    const undone = await boss.do('undo', request)
    expect(await boss.lines(id)).toEqual(['alpha', 'beta'])
    const after = numberIn(await boss.read(id))
    expect(after).toBe(before + 2)
    const change = await update(id, 'L1', 'latest')
    const retried = await boss.do('undo', request)
    expect(await boss.lines(id)).toEqual(['latest', 'beta'])
    const multi = await boss.do('undo', { of: [change, await update(other, 'L1', 'second')] })
    expect(multi).toMatchObject({ status: 'done' })
    expect(multi).not.toHaveProperty('revision')
    expect(await boss.lines(other)).toEqual(['initial'])
    const solo = await boss.do('undo', { of: [await update(id, 'L1', 'solo')] })
    const redo = await boss.do('undo', { of: [idIn(solo, 'change')] })
    expect(await boss.lines(id)).toEqual(['solo', 'beta'])
    expect([undone['revision'], retried['revision'], solo['revision'], redo['revision']]).toEqual([
      after,
      after,
      after + 4,
      after + 5,
    ])
  } finally {
    await office.close()
    await place.drop()
  }
}, 120000)
