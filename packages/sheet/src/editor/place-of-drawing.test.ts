import { Schema } from 'effect'
import { expect, it } from 'vitest'
import { UserText } from '@office/core'
import { contextOf, done, atNine, openSheet, calculated } from '../changing/on-the-rich-workbook.ts'
import { writtenWorkbook } from '../calculator/written-workbook.ts'
import { inFileOrder } from '@office/draw/editor'
import { drawingOfPlace, orderOfPlace, pickOfPlace, startAt } from './choice-keys.ts'

it('U05 a chart has an address that people read, and the address leads back to the chart', () => {
  const file = openSheet(calculated(writtenWorkbook({ sheets: { Plan: { A1: 1, A2: 2 }, 'Own plan': { A1: 1 } } }))),
    { reader } = file
  const add = (on: string, name: string): string => {
    const before = new Set(reader.sheets.flatMap((s) => s.parts.drawings.map((d) => d.id)))
    done(
      file.request(
        [{ edit: 'addChart', on, kind: 'column', data: { series: [{ name: 'One', values: 'Plan!A1:A2' }] } }],
        contextOf('u_1', name),
        atNine,
      ),
    )
    const id = reader.sheets.flatMap((s) => s.parts.drawings.map((d) => d.id)).find((one) => !before.has(one)) ?? ''
    if (name !== '')
      done(file.request([{ edit: 'placeOnSheet', shape: id, name }], contextOf('u_1', `${name}x`), atNine))
    return id
  }
  const address = (id: string): string | undefined => reader.addressOf(Schema.decodeUnknownSync(UserText)(id)),
    one = add("'Own plan'!C4", 'Sales'),
    two = add('Plan!C4', 'Q1')
  expect(address(one)).toBe("'Own plan'!Sales")
  expect(address(two)).toBe(`Plan!${two}`)
  for (const [id, sheet] of [
    [one, 'Own plan'],
    [two, 'Plan'],
  ] as const)
    for (const place of [id, address(id) ?? '']) {
      expect(pickOfPlace(reader, place)).toBe(undefined)
      expect(drawingOfPlace(reader, place)?.drawing.id).toBe(id)
      expect(startAt(reader, place)).toMatchObject({ asked: true, drawing: id, sheet: { name: sheet } })
    }
  expect(drawingOfPlace(reader, 'Plan!Nothing')).toBe(undefined)
  expect(startAt(reader, 'Plan!Nothing')).toMatchObject({ asked: false, drawing: undefined, sheet: { name: 'Plan' } })
})

it('C01 comments stand in the order of the sheets and their cells', () => {
  const file = openSheet(calculated(writtenWorkbook({ sheets: { Plan: { A1: 1, B2: 2, A10: 3 }, Deals: { A1: 1 } } }))),
    { reader } = file
  for (const at of ['Deals!A1', 'Plan!A10', 'Plan!B2', 'Plan!A2'])
    done(file.request([{ edit: 'addComment', at, text: at }], contextOf('u_1', at.replace(/\W/g, '')), atNine))
  expect(inFileOrder(reader.margin.comments, (at) => orderOfPlace(reader, at)).map((c) => c.text)).toEqual([
    'Plan!A2',
    'Plan!B2',
    'Plan!A10',
    'Deals!A1',
  ])
})
