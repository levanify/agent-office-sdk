import { joinedTypes } from '@office/server'
import { expect, it } from 'vitest'
import { sheetWith } from './changed-in-office.ts'
import { company, idIn, makePlace, numberIn, openOffice } from './test-office.ts'

it('E09 S26 samples 100 plain note acknowledgements on 20,000 cells with dependent formulas [cap:SH-65] [cap:CMD-SPREADSHEET-SET-NOTE]', async () => {
  const types = await joinedTypes(new URL('../../../draw/fonts/', import.meta.url))
  const place = await makePlace()
  const server = openOffice(place, { types })
  try {
    const { boss, shared } = await company(server, 'pricing')
    const values = Array.from({ length: 2000 }, (_, row) => [
      ...Array.from({ length: 9 }, (_, column) => row * 10 + column),
      '=SUM(A' + (row + 1) + ':I' + (row + 1) + ')',
    ])
    const id = await sheetWith(boss, 'Service', values, shared)
    const samples: number[] = []
    const cell = 'Sheet1!B1000'
    for (let n = 1; n <= 100; n++) {
      const read = await boss.do('fetch', { id, what: 'outline' })
      expect(numberIn(read)).toBe(n)
      const input = {
        id,
        request: idIn(read, 'request'),
        seen: [idIn(read, 'seen')],
        baseRevision: n,
        edits: [{ edit: 'setNote', cell, text: 'Invoice ' + n }],
      }
      const start = performance.now()
      const result = await boss.do('edit', input)
      samples.push(performance.now() - start)
      expect(numberIn(result)).toBe(n + 1)
    }
    expect(await boss.read(id, { what: 'object', place: cell })).toMatchObject({
      revision: 101,
      objects: [{ cell: { value: 9991, note: 'Invoice 100' } }],
    })
    expect(await boss.read(id, { what: 'object', place: 'Sheet1!J1000' })).toMatchObject({
      revision: 101,
      objects: [{ cell: { value: 89946 } }],
    })
    expect(samples).toHaveLength(100)
    expect(samples.every((ms) => Number.isFinite(ms) && ms >= 0)).toBe(true)
    process.stdout.write('NOTE_ACK_MS ' + JSON.stringify(samples) + '\n')
  } finally {
    await server.close()
    await place.drop()
  }
}, 120_000)
