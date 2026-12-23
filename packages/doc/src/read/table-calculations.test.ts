import { mapElements, OfficePackage, withAttributes } from '@office/ooxml'
import { expect, it } from 'vitest'
import { documents } from '../public.ts'
import { done, host, main } from '../layout/section-widths.cases.ts'

const table = 'table 1'
const set = (cells: string, expression: string) => ({ edit: 'setTableCells' as const, table, cells, expression })
function list() {
  const file = documents.create('Values', host)
  done(
    file.edit([
      {
        edit: 'addTable',
        where: 'end',
        headingRows: 0,
        totalRow: false,
        content: [
          ['', '2', '4', ''],
          ['3', '6', '5', ''],
          ['7', '8', '9', ''],
        ],
      },
    ]),
  )
  return file
}
function at(file: ReturnType<typeof list>, cell: string) {
  return done(file.read({ what: 'object', place: table + ' ' + cell })).objects?.[0]
}
it('W03 calculates every supported aggregate, follows changed inputs and refuses to overwrite a hyperlink [cap:DO-35]', () => {
  const file = list()
  done(
    file.edit([
      set('A1', '=AVERAGE(BELOW)'),
      set('D1', '=PRODUCT(LEFT)'),
      set('D2', '=MAX(B1:C3)-MIN(B1:C3)'),
      set('D3', '=COUNT(ABOVE)+0.1+0.2'),
    ]),
  )
  expect(['A1', 'D1', 'D2', 'D3'].map((c) => at(file, c)?.text)).toEqual(['5', '40', '7', '2.3'])
  done(file.edit([set('A2', '=SUM(RIGHT)')]))
  expect(at(file, 'A2')?.text).toBe('18')
  expect(at(file, 'D1')?.text).toBe('100')
  done(file.edit([{ edit: 'setHyperlink', at: table + ' B1', to: 'https://example.org/data' }]))
  const saved = done(file.save())
  expect(file.edit([set('B1', '=7')])).toHaveProperty('refused', 'invalid')
  expect(done(file.save())).toEqual(saved)
})
it('W03 preserves the cached value of an imported locked calculation on edits and reopen [cap:DO-35]', () => {
  const file = list()
  done(file.edit([set('D1', '=SUM(B1:C1)')]))
  const pack = OfficePackage.open(done(file.exportOffice()).bytes)
  const root = pack.xml(main)
  if (!root) throw Error('Missing Word part')
  pack.setXml(
    main,
    mapElements(root, (e) =>
      e.name === 'w:fldChar' && e.attributes['w:fldCharType'] === 'begin'
        ? withAttributes(e, { 'w:fldLock': 'true' })
        : e,
    ),
  )
  const loaded = done(documents.importOffice(pack.save(), 'Locked.docx', host))
  done(loaded.edit([{ edit: 'setText', at: table + ' B1', text: '99' }]))
  expect(at(loaded, 'D1')?.text).toBe('6')
  expect(at(loaded, 'D1')?.documentCell?.expression).toBeUndefined()
  expect(loaded.edit([set('D1', '=4')])).toHaveProperty('refused', 'invalid')
  const copy = done(documents.importOffice(done(loaded.exportOffice()).bytes, 'Kept.docx', host))
  expect(at(copy, 'D1')?.text).toBe('6')
})
