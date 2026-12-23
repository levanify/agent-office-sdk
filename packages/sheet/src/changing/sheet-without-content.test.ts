import { isRefusal } from '@office/core'
import { OfficePackage, textOfBytes } from '@office/ooxml'
import { expect, it } from 'vitest'
import { opened, written } from '../file/made-file.ts'
import { arrive } from '../file/office-file.ts'
import { saveSnapshot } from '../file/snapshot.ts'
import { atNine, contextOf, done, faultsOf, fromFile, openSheet, shown } from './on-the-rich-workbook.ts'

const relations = 'xl/_rels/workbook.xml.rels',
  sheet = 'xl/worksheets/sheet2.xml'
function without(what: 'its place' | 'its part'): Uint8Array {
  const pack = OfficePackage.open(
      written(
        fromFile({
          sheets: [
            { name: 'One', rows: '' },
            { name: 'Module', rows: '' },
          ],
        }).reader,
      ).bytes,
    ),
    book = textOfBytes(pack.bytes('xl/workbook.xml') ?? new Uint8Array())
  if (what === 'its part') {
    pack.remove(sheet)
    return pack.save()
  }
  pack.setBytes('xl/workbook.xml', new TextEncoder().encode(book.replace(/(name="Module"[^>]*r:id=")[^"]*/, '$1')))
  pack.setBytes(
    relations,
    new TextEncoder().encode(
      textOfBytes(pack.bytes(relations) ?? new Uint8Array()).replace(/<Relationship [^>]*sheet2\.xml[^>]*>/, ''),
    ),
  )
  pack.remove(sheet)
  return pack.save()
}
it.each(['its place', 'its part'] as const)('F01 keeps what is written on a sheet that came without %s', (what) => {
  if (what === 'its part') {
    const came = arrive(without(what), 'Plan.xlsx')
    expect(isRefusal(came) ? [came.refused, came.message] : 'it opened').toEqual([
      'invalid',
      'The cells of a sheet are missing from this file. Open it in Excel, let Excel repair it, and save it again',
    ])
    return
  }
  const file = openSheet(saveSnapshot(opened(without(what))))
  done(file.request([{ edit: 'setCells', at: 'Module!B2', values: [['kept']] }], contextOf(), atNine))
  const again = openSheet(saveSnapshot(opened(written(file.reader).bytes)))
  expect([again.reader.sheets.map((s) => s.name), shown(again, 'Module!B2'), faultsOf(file)]).toEqual([
    ['One', 'Module'],
    ['kept'],
    [],
  ])
})
