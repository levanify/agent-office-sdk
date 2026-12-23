import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { documents } from '../public.ts'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw Error(value.message)
  return value
}
function filled(format: string): string | undefined {
  const file = documents.create('Invoice', { context: shelfContext }),
    paragraph = 'Pay {{total:number:' + format + '}}'
  done(file.edit([{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph }] }]))
  const result = file.edit([{ edit: 'populate', values: { total: 1234.5 } }])
  return isRefusal(result) ? result.message : done(file.read()).text?.[0]?.text
}
it('W01 refuses a number format that would hide the number and keeps common formats [cap:DO-56] [cap:CMD-DOCUMENT-POPULATE]', () => {
  const formats = ['0', '#,##0.00', '$#,##0.00', '0.0%', '#,##0 €']
  expect(formats.map(filled)).toEqual(['Pay 1235', 'Pay 1,234.50', 'Pay $1,234.50', 'Pay 123450.0%', 'Pay 1,235 €'])
  for (const format of ['yyyy', '[[$', ';;;', '0/0/0', 'abc'])
    expect(filled(format)).toMatch(/total.*unknown number format/)
})
