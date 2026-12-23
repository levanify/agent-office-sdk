import { describe, expect, it } from 'vitest'
import { atNine, contextOf, done, formulas, openSheet, shown, type OpenSheet } from './on-the-rich-workbook.ts'
import { doing, made, refusedFor, undone, type Asked } from './trying-edits.ts'

const typed = (formula: string): Asked => ({ edit: 'setCells', at: 'Plan!F1', values: [[formula]] })
const plan = (): OpenSheet =>
  made(
    { Plan: { A1: 2, A2: 3, B1: '=BADNAME', B2: '=IFERROR(BADNAME,0)', B3: '=CELL("color",A1)', B4: '=A1+1' } },
    { Rate: '=0.1', Twice: '=LAMBDA(x,x*2)' },
  )
const never = [
  '=BADNAME',
  '=IFERROR(BADNAME,0)',
  '=SUM(1,BADNAME,2)+LET(a,1,a)',
  '=LET(a,1,b+a)',
  '=LAMBDA(x,y)(1)',
  '=NOFUNCTION(1)',
  '=IF(A1=1,NOFUNCTION(1),2)',
  '=CELL("color",A1)',
  '=IFERROR(CELL("Prefix",A1),0)',
  '=CELL("row")',
  '=XMATCH(1,A1:A2,3)',
  '=XLOOKUP(1,A1:A2,A1:A2,,3)',
  '=SUM(Nothing[Price])',
  '=[9]Other!A1',
]
const always = [
  '=Rate*A1',
  '=Twice(A1)',
  '=LET(a,1,b,a+1,a+b)',
  '=LET(f,LAMBDA(x,x+1),f(A1))',
  '=LAMBDA(x,y,x*y)(2,3)',
  '=MAP(A1:A2,LAMBDA(v,v*Rate))',
  '=CELL("row",A1)',
  '=CELL("filename",A1)',
  '=CELL(IF(A1=2,"row","col"),A1)',
  '=XMATCH(2,A1:A2)',
  '=TRUE',
  '=IFERROR(1/0,"BADNAME")',
  '=#REF!+1',
  '=SUM(A1:A2)',
]
describe('a new formula', () => {
  it.each(never)('N14 is refused when we cannot calculate it: %s', (formula) => {
    expect(refusedFor(plan(), typed(formula))).toBe('unsupported')
  })
  it.each(always)('N14 is written when we can: %s', (formula) => {
    expect(refusedFor(plan(), typed(formula))).toBe('it was changed')
  })
  it('N14 is refused in inserted rows, in a name, in replaced text, when it is copied, and when it is filled', () => {
    const asked: readonly Asked[] = [
      { edit: 'insertRows', before: 'Plan!2', values: [['=BADNAME']] },
      { edit: 'insertColumns', before: 'Plan!B', values: [['=BADNAME']] },
      { edit: 'setName', name: 'Next', means: '=BADNAME*2' },
      { edit: 'replaceText', find: 'A1+1', replacement: 'BADNAME+1', formulas: 'change' },
      { edit: 'copyCells', from: 'Plan!B1', to: 'Plan!D1' },
      { edit: 'copyCells', from: 'Plan!B3', to: 'Plan!D1', swap: true },
      { edit: 'fillCells', range: 'Plan!B2:D2', direction: 'right' },
    ]
    for (const edit of asked) expect(refusedFor(plan(), edit), edit.edit).toBe('unsupported')
  })
  it('N14 says what is wrong, and what to do', () => {
    const told = (formula: string): string => {
      const tried = plan().request([typed(formula)], contextOf(), atNine)
      return 'refusal' in tried ? tried.refusal.message : ''
    }
    expect(told('=BADNAME+1')).toMatch(/no name or table called BADNAME.*quotes.*setName/)
    expect(told('=CELL("color",A1)')).toMatch(/cannot calculate CELL\("color",…\)/)
  })
  it('N05 is refused with the counts of Excel wherever somebody can write it, and changes nothing [cap:SH-73]', () => {
    const short: readonly Asked[] = [
      typed('=ROUND(A1)'),
      typed('=1+IFERROR(ROUND(A1),2)'),
      { edit: 'insertRows', before: 'Plan!2', values: [['=ROUND(A1)']] },
      { edit: 'setName', name: 'Next', means: '=ROUND(A1)' },
      { edit: 'setArrayFormula', range: 'Plan!F1:F2', formula: '=ROUND(A1:A2)' },
      { edit: 'replaceText', find: 'A1+1', replacement: 'ROUND(A1)', formulas: 'change' },
      {
        edit: 'setInputRule',
        range: 'Plan!A1',
        rule: { allow: 'formula', formula: '=ROUND(A1)>1' },
        whenWrong: { do: 'stop', text: 'No' },
      },
      {
        edit: 'setConditionalFormats',
        range: 'Plan!A1',
        rules: [{ when: 'formula', formula: '=ROUND(A1)>1', look: { fill: '#FF0000' } }],
      },
    ]
    for (const edit of short) {
      const file = plan(),
        before = file.save(),
        tried = file.request([edit], contextOf(), atNine)
      const refusal = 'refusal' in tried ? tried.refusal : undefined
      expect(refusal?.refused, JSON.stringify(edit)).toBe('invalid')
      expect(refusal?.message, JSON.stringify(edit)).toContain('ROUND takes 2 arguments, this has 1')
      expect(file.save()).toEqual(before)
    }
    const old = made({ Plan: { A1: 1, B1: '=ROUND(A1)' } })
    for (const edit of [
      { edit: 'copyCells', from: 'Plan!B1', to: 'Plan!D1' },
      { edit: 'fillCells', range: 'Plan!B1:B3', direction: 'down' },
    ])
      expect(refusedFor(old, edit), edit.edit).toBe('invalid')
  })
  it('N05 lets a workbook that already has such a formula be edited, saved, undone and opened again [cap:SH-73]', () => {
    const file = made({ Plan: { A1: 1, B1: '=ROUND(A1)', C1: '=IFERROR(ROUND(A1),7)' } })
    expect(undone(file, { edit: 'setCells', at: 'Plan!A1', values: [[5]] })).toBe(true)
    const again = doing(openSheet(file.save()), { edit: 'insertRows', before: 'Plan!1', values: [['Title']] })
    expect(formulas(again, 'Plan!B2 Plan!C2')).toEqual(['ROUND(A2)', 'IFERROR(ROUND(A2),7)'])
    expect(shown(again, 'Plan!B2 Plan!C2')).toEqual([{ error: '#VALUE!' }, 7])
  })
  it('N14 stays possible when its name, its table or its sheet is made in the same request', () => {
    const file = plan(),
      edits = [
        { edit: 'addSheet', name: 'Costs' },
        {
          edit: 'setCells',
          at: 'Costs!A1',
          values: [
            ['Price', 'Units'],
            [4, 5],
            [6, 7],
          ],
        },
        { edit: 'setCells', at: 'Plan!F1', values: [['=Costs!A2*Later'], ['=SUM(Sales[Price])']] },
        { edit: 'setName', name: 'Later', means: '=10' },
        { edit: 'setTable', range: 'Costs!A1:B3', name: 'Sales' },
      ]
    done(file.request(edits, contextOf(), atNine))
    expect(shown(file, 'Plan!F1 Plan!F2')).toEqual([40, 10])
  })
  it('N14 leaves the formulas of a file as they are when it is opened, saved and changed elsewhere', () => {
    const file = doing(
      openSheet(plan().save()),
      { edit: 'setCells', at: 'Plan!A1', values: [[5]] },
      { edit: 'insertRows', before: 'Plan!1', values: [['Title']] },
    )
    expect(formulas(file, 'Plan!B2 Plan!B3 Plan!B4')).toEqual(['BADNAME', 'IFERROR(BADNAME,0)', 'CELL("color",A2)'])
  })
  it('N04 keeps 15 digits of a number, as Excel does when somebody types it, and a file keeps what it says', () => {
    const file = made({ Plan: { A1: 1, B1: '=A1+0.12345678901234567' } })
    doing(file, {
      edit: 'setCells',
      at: 'Plan!F1',
      values: [
        ['=A1*12345678901234567'],
        ['=A1+0.12345678901234567'],
        ['=A1+1.00'],
        ['=A1+1234567890123456.5'],
        ['=A1+1.23456789012345678E+20'],
      ],
    })
    expect(formulas(file, 'Plan!F1 Plan!F2 Plan!F3 Plan!F4 Plan!F5 Plan!B1')).toEqual([
      'A1*12345678901234500',
      'A1+0.123456789012345',
      'A1+1.00',
      'A1+1234567890123450',
      'A1+1.23456789012345E+20',
      'A1+0.12345678901234567',
    ])
  })
})
