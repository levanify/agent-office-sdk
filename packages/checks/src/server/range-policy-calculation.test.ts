import { isRefusal } from '@office/core'
import { fileWorkers, joinedTypes, type Workshop } from '@office/server'
import { expect, it } from 'vitest'
import { cellsIn, openFiles, sheetWith } from './changed-in-office.ts'
import { company, good, idIn, joins, makePlace, numberIn, openOffice } from './test-office.ts'

const write = { edit: 'setCells', at: 'Sheet1!A1', values: [[2]] }
const rule = (grants: readonly string[] | null) => ({ edit: 'rangePolicy', range: 'Sheet1!D10', grants })

async function calculator(after?: () => Promise<void>) {
  const place = await makePlace()
  const fonts = new URL('../../../draw/fonts/', import.meta.url)
  const types = await joinedTypes(fonts)
  const workers = fileWorkers(fonts, () => undefined, { seconds: 300, secondsToStart: 300 })
  let calculated = 0
  const workshop: Workshop = {
    run: async (name, takes, whose) => {
      if (name === 'calculate') calculated++
      const result = await workers.run(name, takes, whose)
      if (name === 'calculate') await after?.()
      return result
    },
    close: () => workers.close(),
  }
  const office = openOffice(place, { types, workshop })
  return { office, place, count: () => calculated }
}

it('P10 S18 checks the actual formula label change on both sides of the server calculation limit [cap:SH-71] [cap:CMD-SPREADSHEET-RANGE-POLICY]', async () => {
  const { office, place, count } = await calculator()
  try {
    const acme = await company(office, 'acme')
    const { boss } = acme
    const mia = await joins(office, acme, 'mia', 'editor')
    const member = good(await office.settings.me(mia.key)).person.id
    for (const size of [3, 184]) {
      const id = await sheetWith(boss, 'Currency ' + size, [[1]], acme.shared)
      await boss.edit(id, [
        { edit: 'setCells', at: 'Sheet1!D10', values: [['=IF(A1=MDETERM(MUNIT(' + size + ')),"USD","EUR")']] },
      ])
      await boss.edit(id, [rule([member])])
      const state = async () => [await cellsIn(boss, id, 'Sheet1!A1'), await cellsIn(boss, id, 'Sheet1!D10')]
      expect(await state()).toEqual([[[1]], [['USD']]])
      const before = count()
      const answer = await boss.tryEdit(id, [write])
      expect(count() - before).toBe(size === 3 ? 0 : 1)
      expect(isRefusal(answer) ? answer.refused : 'saved').toBe('not_allowed')
      expect(await state()).toEqual([[[1]], [['USD']]])
      expect(numberIn(await boss.read(id, { what: 'outline' }))).toBe(3)
      const updated = await mia.edit(id, [write])
      expect(await state()).toEqual([[[2]], [['EUR']]])
      const inverse = await mia.do('undo', { of: [idIn(updated, 'change')] })
      expect(inverse).toHaveProperty('status', 'done')
      expect(numberIn(await boss.read(id, { what: 'outline' }))).toBe(5)
      expect(await state()).toEqual([[[1]], [['USD']]])
    }
  } finally {
    await office.close()
    await place.drop()
  }
}, 120000)
it('P10 E07 refuses to restore a grant after its member has left the organization [cap:SH-71] [cap:CMD-SPREADSHEET-RANGE-POLICY]', async () => {
  const files = await openFiles()
  try {
    const { boss, mia, office, acme } = files
    const id = await sheetWith(boss, 'Former member', [[1]], acme.shared)
    const member = good(await office.settings.me(mia.key)).person.id
    await boss.edit(id, [rule([member])])
    await boss.edit(id, [rule(null)])
    good(await office.settings.removePerson(boss.key, member))
    expect(await boss.send('restore', { id, revision: 2, baseRevision: 3, changeId: boss.changeId() })).toHaveProperty(
      'refused',
      'not_allowed',
    )
    expect(numberIn(await boss.read(id, { what: 'outline' }))).toBe(3)
    await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!D10', values: [[9]] }])
    expect(await cellsIn(boss, id, 'Sheet1!D10')).toEqual([[9]])
  } finally {
    await files.close()
  }
}, 120000)

it('P10 S18 rechecks target membership after a delayed calculation before committing a grant [cap:SH-71] [cap:CMD-SPREADSHEET-RANGE-POLICY]', async () => {
  let leave: (() => Promise<void>) | undefined
  const { office, place, count } = await calculator(async () => {
    const remove = leave
    leave = undefined
    await remove?.()
  })
  try {
    const acme = await company(office, 'acme')
    const { boss } = acme
    const mia = await joins(office, acme, 'mia', 'editor')
    const member = good(await office.settings.me(mia.key)).person.id
    const owner = good(await office.settings.me(boss.key)).person.id
    const id = await sheetWith(boss, 'Change', [[1]], acme.shared)
    await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!D10', values: [['=IF(A1=MDETERM(MUNIT(184)),"USD","EUR")']] }])
    const before = count()
    leave = async () => {
      good(await office.settings.removePerson(boss.key, member))
    }
    const answer = await boss.tryEdit(id, [write, rule([owner, member])])
    expect(count() - before).toBe(1)
    expect(isRefusal(answer) ? answer.refused : 'saved').toBe('not_allowed')
    expect(numberIn(await boss.read(id, { what: 'outline' }))).toBe(2)
    expect(await cellsIn(boss, id, 'Sheet1!A1')).toEqual([[1]])
    expect(await cellsIn(boss, id, 'Sheet1!D10')).toEqual([['USD']])
  } finally {
    await office.close()
    await place.drop()
  }
}, 120000)
