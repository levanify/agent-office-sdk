import { describe, expect, it } from 'vitest'
import { atNine, contextOf, shown } from '../changing/on-the-rich-workbook.ts'
import { doing, made } from '../changing/trying-edits.ts'

const type = (at: string, text: string) => ({ edit: 'setCells', at: `S!${at}`, values: [[text]] })
describe('formulas and ranges that are very long', () => {
  it('N02 calculates long rows of operators of every kind', () => {
    const file = doing(made({ S: { A1: 1 } }), type('B2', `=${'1+'.repeat(3_999)}1`), type('B3', `=${'A1-'.repeat(2_600)}A1`), type('B4', `="${'a"&"'.repeat(1_900)}a"`), type('B5', `=${'1^'.repeat(3_999)}1`), type('B6', `=SUM(${'A1,'.repeat(250)}A1)`))
    expect(shown(file, 'S!B2 S!B3 S!B5 S!B6')).toEqual([4_000, -2_599, 1, 251])
    expect(String(shown(file, 'S!B4')[0])).toHaveLength(1_901)
  })
  it.each([['(', ')'], ['-', ''], ['+', ''], ['ABS(', ')'], ['@', ''], ['(1,', ')'], ['{', '}']])('N02 answers a formula that nests %s very deeply, and never breaks', (open, close) => {
    const file = made({ S: { A1: 1 } }), tried = file.request([type('B2', `=${open.repeat(1_500)}2${close.repeat(1_500)}`)], contextOf(), atNine)
    if ('refusal' in tried) expect(tried.refusal.refused).toBe('invalid'); else expect(shown(file, 'S!B2')).toHaveLength(1)
  })
  it('N02 joins texts with as many separators as a column has', () => {
    const file = doing(made({ S: { A1: ',', A200000: ';' } }), type('C1', '=TEXTJOIN(A1:A200000,TRUE,"a","b")'))
    expect(shown(file, 'S!C1')).toEqual(['a,b'])
  })
  it('N02 finds the rate near the one that is guessed when two rates are close together', () => {
    const file = doing(made({ S: { A1: 1 } }), type('B1', '=XIRR({-100,221.1,-122.211},{40000,40365,40730},0.1)'), type('B2', '=XIRR({-100,221.1,-122.211},{40000,40365,40730},0.115)'))
    expect(shown(file, 'S!B1 S!B2').map((v) => Number(v).toFixed(5))).toEqual(['0.10100', '0.11000'])
  })
})
