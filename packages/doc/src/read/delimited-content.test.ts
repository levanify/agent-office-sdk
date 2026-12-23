import { isRefusal } from '@office/core'
import { expect, it } from 'vitest'
import { documents } from '../public.ts'
import { done, host } from '../layout/section-widths.cases.ts'

const text = { edit: 'addTable', convert: { direction: 'toText', table: 'table 1', delimiter: 'pipe' } } as const
const table = {
  edit: 'addTable',
  convert: { direction: 'toTable', from: 'paragraph 1', through: 'paragraph 3', delimiter: 'pipe' },
} as const
it('W03 restores empty single-column records with the typed conversion command [cap:DO-36]', () => {
  const file = documents.create('Three rows', host)
  done(
    file.edit([
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: [{ paragraph: '  North' }, { paragraph: '' }, { paragraph: 'South  ' }],
      },
    ]),
  )
  done(file.edit([table]))
  done(file.edit([text]))
  const copy = done(documents.importOffice(done(file.exportOffice()).bytes, 'Single column.docx', host))
  expect([1, 2, 3].map((i) => done(copy.read({ what: 'object', place: 'paragraph ' + i })).objects?.[0]?.text)).toEqual(
    ['  North', '', 'South  '],
  )
})
it('W03 protects formulas, comments and inner tables against conversion to plain text [cap:DO-36]', () => {
  const cases: Parameters<ReturnType<typeof documents.create>['edit']>[0] = [
    { edit: 'setTableCells', table: 'table 1', cells: 'B2', expression: '=SUM(ABOVE)' },
    { edit: 'addComment', at: 'table 1 B2', text: 'Check the amount' },
    { edit: 'addTable', where: { inside: 'table 1 A1' }, content: [['Private']], headingRows: 0, totalRow: false },
  ]
  for (const structure of cases) {
    const file = documents.create('Sensitive', host)
    done(
      file.edit([
        {
          edit: 'addTable',
          where: 'end',
          content: [
            ['Count', '2'],
            ['Total', ''],
          ],
          headingRows: 0,
          totalRow: false,
        },
      ]),
    )
    done(file.edit([structure]))
    const before = done(file.save())
    expect(isRefusal(file.edit([text]))).toBe(true)
    expect(done(file.save())).toEqual(before)
  }
})
