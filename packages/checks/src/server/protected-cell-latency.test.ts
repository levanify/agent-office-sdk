import { joinedTypes } from '@office/server'
import type { WorkbookEdit } from '@office/sheet'
import { expect, it } from 'vitest'
import { sheetWith } from './changed-in-office.ts'
import { company, idIn, makePlace, numberIn, openOffice } from './test-office.ts'

it('E09 S18 measures 100 authorized inputs beside protected cells under workbook and sheet rules [cap:SH-69] [cap:SH-70] [cap:SH-71]', async () => {
  const types = await joinedTypes(new URL('../../../draw/fonts/', import.meta.url))
  const place = await makePlace()
  const office = openOffice(place, { types })
  try {
    const { boss, shared } = await company(office, 'controls')
    const values = Array.from({ length: 2000 }, (_, row) => [
      ...Array.from({ length: 9 }, (_, column) => row * 10 + column),
      '=SUM(A' + (row + 1) + ':I' + (row + 1) + ')',
    ])
    const id = await sheetWith(boss, 'Input', values, shared)
    const at = 'Sheet1!B1000'
    const policy = [
      { edit: 'protectWorkbook', on: true, allowed: [] },
      { edit: 'protectSheet', sheet: 'Sheet1', on: true, editable: at, allowed: ['selectUnlockedCells'] },
    ] satisfies WorkbookEdit[]
    await boss.edit(id, policy)
    const samples: number[] = []
    for (let n = 1; n <= 100; n++) {
      const read = await boss.do('fetch', { id, what: 'outline' })
      expect(numberIn(read)).toBe(n + 1)
      const input = {
        id,
        request: idIn(read, 'request'),
        seen: [idIn(read, 'seen')],
        baseRevision: n + 1,
        edits: [{ edit: 'setCells', at, values: [[n]] }],
      }
      const start = performance.now()
      const result = await boss.do('edit', input)
      samples.push(performance.now() - start)
      expect(numberIn(result)).toBe(n + 2)
    }
    expect(await boss.tryEdit(id, [{ edit: 'setCells', at, values: [[0, 0]] }])).toHaveProperty(
      'refused',
      'not_allowed',
    )
    expect(await boss.tryEdit(id, [{ edit: 'addSheet', name: 'Other' }])).toHaveProperty('refused', 'not_allowed')
    const cells = await boss.read(id, { what: 'object', place: 'Sheet1!B1000:C1000' })
    expect(cells).toMatchObject({
      revision: 102,
      objects: [
        {
          cell: {
            value: 100,
            structure: { allowed: [] },
            protection: { locked: false, allowed: ['selectUnlockedCells'] },
          },
        },
        { cell: { value: 9992, protection: { locked: true } } },
      ],
    })
    expect(await boss.read(id, { what: 'object', place: 'Sheet1!J1000' })).toMatchObject({
      revision: 102,
      objects: [{ cell: { value: 80055 } }],
    })
    expect(samples).toHaveLength(100)
    expect(samples.every((ms) => Number.isFinite(ms) && ms >= 0)).toBe(true)
    process.stdout.write('PROTECTED_INPUT_MS ' + JSON.stringify(samples) + '\n')
  } finally {
    await office.close()
    await place.drop()
  }
}, 120_000)
