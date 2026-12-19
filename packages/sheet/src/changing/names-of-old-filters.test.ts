import { isRefusal, type RawEdit } from '@office/core'
import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { leaveAsOffice } from '../file/office-file.ts'
import { atNine, contextOf, done, faultsOf, fromFile, type OpenSheet } from './on-the-rich-workbook.ts'

const filterOf = (sheet: string, at: number): string => `<definedName name="_xlnm._FilterDatabase" localSheetId="${at}" hidden="1">${sheet}!$A$1:$B$2</definedName>`
const made = (): OpenSheet => fromFile({ sheets: [{ name: 'One', rows: '' }, { name: 'Two', rows: '' }], workbook: { after: `<definedNames>${filterOf('Two', 1)}${filterOf('One', 0)}</definedNames>` } })
const namesIn = ({ reader }: OpenSheet): string => { const left = leaveAsOffice(reader, 'full', '2026-12-19T00:00:00Z'); return isRefusal(left) ? left.message : /<definedNames>.*<\/definedNames>/.exec(OfficePackage.open(left.bytes).text('xl/workbook.xml') ?? '')?.[0] ?? 'none' }
it.each<readonly [string, RawEdit]>([['deleted', { edit: 'deleteSheet', sheet: 'Two' }], ['moved', { edit: 'moveSheet', sheet: 'Two', position: 1 }]])('F06 forgets the name of a filter that is no longer there when its sheet is %s', (_how, edit) => {
  const file = made(), before = namesIn(file)
  done(file.request([edit], contextOf(), atNine))
  expect({ before: before.match(/localSheetId/g)?.length, after: namesIn(file), faults: faultsOf(file) }).toEqual({ before: 2, after: 'none', faults: [] })
})
