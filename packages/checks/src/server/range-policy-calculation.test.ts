import { isRefusal } from '@office/core'
import { fileWorkers, joinedTypes, type Workshop } from '@office/server'
import { expect, it } from 'vitest'
import { cellsIn, openFiles, sheetWith } from './changed-in-office.ts'
import { company, good, idIn, joins, makePlace, numberIn, openOffice } from './test-office.ts'

const write = { edit: 'setCells', at: 'Sheet1!A1', values: [[2]] }
const rule = (grants: readonly string[] | null) => ({ edit: 'rangePolicy', range: 'Sheet1!D10', grants })

it('P10 S18 checks the actual formula label change on both sides of the server calculation limit [cap:SH-71] [cap:CMD-SPREADSHEET-RANGE-POLICY]', async () => {
  const place = await makePlace()
  const fonts = new URL('../../../draw/fonts/', import.meta.url)
  const types = await joinedTypes(fonts)
  const workers = fileWorkers(fonts, () => undefined, { seconds: 300, secondsToStart: 300 })
  let calculated = 0
  const workshop: Workshop = {
    run: async (name, takes, whose) => {
      if (name === 'calculate') calculated++
      return workers.run(name, takes, whose)
    },
    close: () => workers.close(),
  }
  const office = openOffice(place, { types, workshop })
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
      const before = calculated
      const answer = await boss.tryEdit(id, [write])
      expect(calculated - before).toBe(size === 3 ? 0 : 1)
      expect(isRefusal(answer) ? answer.refused : 'saved').toBe('not_allowed')
      expect(await state()).toEqual([[[1]], [['USD']]])
      expect(numberIn(await boss.read(id, { what: 'outline' }))).toBe(3)
      const updated = await mia.edit(id, [write])
      expect(await state()).toEqual([[[2]], [['EUR']]])
      const inverse = await mia.do('undo', { of: [idIn(updated, 'change')] })
      expect(numberIn(inverse)).toBe(5)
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
