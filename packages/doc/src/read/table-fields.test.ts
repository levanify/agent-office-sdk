import { isRefusal } from '@office/core'
import { child, childrenOf, everyElement, OfficePackage, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { documents, openSnapshot, read } from '../public.ts'
import { done, host, main } from '../layout/section-widths.cases.ts'

const table = 'table 1'
const formula = (cells: string, expression: string | null) => ({
  edit: 'setTableCells' as const,
  table,
  cells,
  expression,
})
const sum = '=SUM(ABOVE)'
function source() {
  const file = documents.create('Statement', host)
  done(
    file.edit([
      {
        edit: 'addTable',
        where: 'end',
        headingRows: 1,
        totalRow: true,
        content: [
          ['Team', 'Revenue', 'Costs', 'Net'],
          ['North', '4', '2', ''],
          ['South', '7', '3', ''],
          ['Total', '', '', ''],
        ],
      },
    ]),
  )
  return file
}
function item(file: ReturnType<typeof source>, name: string) {
  const first = done(file.read({ what: 'object', place: table + ' ' + name })).objects?.[0]
  if (!first) throw Error('Missing ' + name)
  return first
}
it('W03 recalculates a moved total, dependent arithmetic and DOCX instruction after row insertion and undo [cap:CMD-DOCUMENT-SET-TABLE-CELLS] [cap:DO-35]', () => {
  const file = source()
  expect(isRefusal(file.edit([formula('B4', sum), formula('C4', sum), formula('D4', '=(B4-C4)*2')]))).toBe(false)
  const total = item(file, 'B4')
  expect(total).toMatchObject({ text: '11', documentCell: { expression: sum } })
  expect(item(file, 'D4').text).toBe('12')
  const old = done(
    read(openSnapshot(done(file.save())), {
      what: 'object',
      place: total.id,
      historyDisplay: '2026-12-19',
      role: 'editor',
      after: undefined,
      limit: 1,
    }),
  )
  expect(old.objects?.[0]).not.toHaveProperty('documentCell')
  done(file.edit([{ edit: 'setText', at: table + ' B2', text: '10' }]))
  expect(item(file, 'D4').text).toBe('24')
  done(file.undo())
  expect(item(file, 'D4').text).toBe('12')
  done(file.edit([{ edit: 'insertTableRows', table, before: 4, content: [['West', '9', '8', '']] }]))
  expect(item(file, 'B5')).toMatchObject({ id: total.id, text: '20', documentCell: { expression: sum } })
  expect(item(file, 'C5').text).toBe('13')
  const bytes = done(file.exportOffice()).bytes
  const tbl = child(child(OfficePackage.open(bytes).xml(main), 'w:body'), 'w:tbl')
  const saved = childrenOf(childrenOf(tbl, 'w:tr')[4], 'w:tc')[1]
  if (!saved) throw Error('Missing saved total')
  const values = (name: string) => [...everyElement(saved)].filter((e) => e.name === name).map((e) => textOf(e).trim())
  expect(values('w:instrText')).toEqual([sum])
  expect(values('w:t')).toEqual(['20'])
  const copy = done(documents.importOffice(bytes, 'Statement.docx', host))
  expect(item(copy, 'B5')).toMatchObject({ text: '20', documentCell: { expression: sum } })
  done(copy.edit([{ edit: 'setText', at: table + ' B4', text: '5' }]))
  expect(item(copy, 'B5').text).toBe('16')
  done(file.undo())
  expect(item(file, 'B4')).toMatchObject({ id: total.id, text: '11' })
  done(file.redo())
  expect(item(file, 'B5').text).toBe('20')
  done(file.edit([formula('B5', null)]))
  expect(item(file, 'B5')).not.toHaveProperty('documentCell.expression')
  expect(item(file, 'B5').text).toBe('20')
})
it('W03 refuses unsafe expressions, bad targets and cycles atomically while evaluating rectangular ranges [cap:DO-35]', () => {
  const file = source()
  expect(isRefusal(file.edit([formula('D2', '=SUM(B2:C3)'), formula('D3', '=D2/2')]))).toBe(false)
  expect([item(file, 'D2').text, item(file, 'D3').text]).toEqual(['16', '8'])
  const before = done(file.save())
  for (const bad of [
    formula('D2', '=D3'),
    formula('D2', '=D2+1'),
    formula('D2', '=1/0'),
    formula('D2', '=Z9'),
    formula('D2', '=DDE(other)'),
    formula('D2', '=SUM([Remote]!A1)'),
    formula('D2', '=SUM(ABOVE) extra'),
    formula('D2', '=' + '('.repeat(33) + '1' + ')'.repeat(33)),
    formula('D2:D3', '=1'),
    { ...formula('D2', '=10'), content: [['5']] },
  ]) {
    expect(file.edit([{ edit: 'setText', at: table + ' B2', text: '0' }, bad])).toHaveProperty('refused', 'invalid')
    expect(done(file.save())).toEqual(before)
  }
})
