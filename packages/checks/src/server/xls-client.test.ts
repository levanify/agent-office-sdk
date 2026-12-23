import { oldWorkbook } from '../engines/old-workbook.ts'
import { expect, it } from 'vitest'
import { cellsIn, given, inOffice, openFiles, sent, sheetWith } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { agentOf, company, good, idIn, joins, numberIn } from './test-office.ts'

it('T14 F11 gives the installed XLS client current values only and enforces revision rights [cap:SH-74] [cap:SH-75]', async () => {
  const files = await openFiles()
  try {
    const { office, acme, boss } = files
    const id = await sheetWith(boss, 'Prices', [[10, '=A1*2']], acme.shared)
    const revision = numberIn(await boss.read(id))
    const external = inOffice(await given(boss, id), (text) => text.replace('<f>A1*2</f>', '<f>FDS("price",A1)</f>'))
    const from = await sent(boss, 'Source.xlsx', external)
    const stale = idIn(
      await boss.do('create', { in: acme.shared, from, type: 'spreadsheet', title: 'Source', asNew: true }),
    )
    await boss.edit(stale, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[11]] }])
    await withInstalledClient(async (connect) => {
      const viewer = connect(await agentOf(await joins(office, acme, 'viewer', 'viewer')))
      const owner = connect(await agentOf(boss))
      const outsider = connect(await agentOf((await company(office, 'outside')).boss))
      const request = { id, format: 'xls' } as const
      const ready = good(await viewer.act('download', request))
      expect(ready).toMatchObject({ status: 'ready', revision, copy: 'clean' })
      expect(ready.notes?.join(' ')).toMatch(/XLS conversion/)
      if (ready.url === undefined) throw Error('Missing XLS address')
      const file = await fetch(ready.url)
      expect(file.ok).toBe(true)
      const bytes = new Uint8Array(await file.arrayBuffer())
      expect(oldWorkbook(bytes)?.sheets[0]?.results.get('1/2')).toBe(20)
      const importId = await sent(boss, 'From client.xls', bytes)
      const create = {
        in: acme.shared,
        type: 'spreadsheet',
        title: 'Converted',
        from: importId,
        changeId: boss.changeId(),
      } as const
      const fresh = idIn(good(await owner.act('create', create)))
      expect(idIn(good(await owner.act('create', create)))).toBe(fresh)
      expect(await cellsIn(boss, fresh, 'Sheet1!A1:B1')).toEqual([[10, 20]])
      await boss.edit(fresh, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[42]] }])
      expect(await cellsIn(boss, fresh, 'Sheet1!A1:B1')).toEqual([[42, 84]])
      expect(await owner.act('download', { ...request, id: fresh, place: 'Sheet1' })).toHaveProperty('status', 'ready')
      expect(await owner.act('download', { ...request, id: fresh, place: 'NoSuchSheet' })).toHaveProperty(
        'refused',
        'invalid',
      )
      expect(await outsider.act('download', request)).toHaveProperty('refused', 'not_found')
      await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[12]] }])
      expect(await viewer.act('download', { ...request, revision })).toHaveProperty('refused', 'not_allowed')
      expect(await owner.act('download', { ...request, revision })).toHaveProperty('status', 'ready')
      for (const numbersOnly of [false, true]) {
        const result = await owner.act('download', { ...request, id: stale, numbersOnly })
        expect(result).toHaveProperty('refused', 'unconfirmed')
        expect(result).not.toHaveProperty('url')
      }
    })
  } finally {
    await files.close()
  }
}, 120000)
