import { describe, expect, it } from 'vitest'
import { NumberFormats, formatNumber, type Formattable } from './number-format.ts'

type Case = readonly [value: Formattable, format: string, text: string]
const expectShown = (cases: readonly Case[]): void => { for (const [value, format, text] of cases) expect(`${format} ${value}: ${formatNumber(value, format).text}`).toBe(`${format} ${value}: ${text}`) }

describe('numbers as Excel shows them', () => {
  it('S06 shows General with eleven characters and no more', () => expectShown([
    [0, 'General', '0'], [1 / 3, 'General', '0.333333333'], [-1234567.891234, 'General', '-1234567.891'], [12345678901, 'General', '12345678901'], [123456789012, 'General', '1.23457E+11'],
    [100000000000, 'General', '1E+11'], [0.00001, 'General', '0.00001'], [0.0000123456, 'General', '1.23456E-05'], [0.000123456789, 'General', '0.000123457'], [0.1 + 0.2, 'General', '0.3'], [1e-300, 'General', '1E-300'],
  ]))
  it('S06 gives General fewer digits in a narrow column, and nothing when even that is too wide', () => {
    expect([8, 6, 4, 3].map((width) => formatNumber(1234.5678, 'General', { width }).text)).toEqual(['1234.568', '1234.6', '1235', ''])
    expect(formatNumber(1234.5678, 'General', { width: 3 }).impossible).toBe(true)
    expect(formatNumber(123456789, 'General', { width: 7 }).text).toBe('1.2E+08')
  })
  it('S06 rounds what a person sees, not the binary number behind it', () => expectShown([[1.005, '0.00', '1.01'], [2.675, '0.00', '2.68'], [-2.5, '0', '-3'], [0.285, '0%', '29%'], [1e21, '0', '1000000000000000000000'], [999.995, '#,##0.00', '1,000.00']]))
  it('S06 shows millions with commas, and negatives in brackets', () => expectShown([
    [1234567.891, '#,##0', '1,234,567'.replace('567', '568')], [1234567, '#,##0.0,,', '1.2'], [1234567, '0.0,,"M"', '1.2M'], [-1234.5, '#,##0.0_);(#,##0.0)', '(1,234.5)'], [1234.5, '#,##0.0_);(#,##0.0)', '1,234.5 '],
    [12, '000,000', '000,012'], [0, '#,###', ''], [0.5, '.00', '.50'], [12, '#.##', '12.'], [5551234, '000-0000', '555-1234'], [1234567, '#,##0_);(#,##0);"-"', '1,234,567 '], [0, '#,##0_);(#,##0);"-"', '-'],
  ]))
  it('S06 keeps the sign of a small negative number, as Excel does', () => expectShown([[-0.001, '0.00', '-0.00'], [-0.001, '0.00;(0.00)', '(0.00)'], [-0.01, '# ?/?', '-0    ']]))
  it('S06 shows percentages and powers of ten', () => expectShown([[0.1234, '0.0%', '12.3%'], [-0.05, '0%;(0%)', '(5%)'], [1234567, '0.00E+00', '1.23E+06'], [0.00012, '0.0E-0', '1.2E-4'], [123456, '##0.0E+0', '123.5E+3'], [9.996, '0.00E+00', '1.00E+01'], [0, '0.00E+00', '0.00E+00']]))
  it('S06 shows fractions with the same choice of numbers as Excel', () => expectShown([[0.75, '# ?/?', ' 3/4'], [5.25, '# ?/?', '5 1/4'], [0.3, '# ?/?', ' 2/7'], [0.93, '# ??/??', ' 40/43'], [1.5, '# ?/8', '1 4/8'], [2, '# ??/??', '2      '], [1.25, '?/?', '5/4'], [0.97, '# ?/2', '1    ']]))
  it('S06 keeps money signs, quoted words and single letters apart from the number', () => expectShown([
    [1234.5, '[$$-409]#,##0.00', '$1,234.50'], [1234.5, '[$€-2] #,##0.00', '€ 1,234.50'], [12, '0"x"', '12x'], [12, '0.0\\x', '12.0x'], [3, '"FY"0"E"', 'FY3E'], [7, '\\A0', 'A7'], [5, '"a;b"0;0', 'a;b5'],
  ]))
  it('S06 chooses the part for a number, zero, a text and a condition', () => {
    expectShown([
      ['word', '0;(0);"-";"<"@">"', '<word>'], ['word', '0.00', 'word'], ['word', '0;(0);"-"', 'word'], [5, ';;;', ''], ['word', ';;;', ''], [5, '"#"@', '#5'],
      [1500, '[>=1000000]0.0,,"M";[>=1000]0.0,"K";0', '1.5K'], [2500000, '[>=1000000]0.0,,"M";[>=1000]0.0,"K";0', '2.5M'], [-500, '[>=1000000]0.0,,"M";[>=1000]0.0,"K";0', '-500'], [10, '[<10]0" low"', '10'], [true, '0.00', 'TRUE'],
    ])
    expect(formatNumber(-5, '0;[Red]0')).toMatchObject({ text: '5', colour: '#FF0000' })
    expect(formatNumber(-5, '[Color10]0;[<0][Blue]0')).toMatchObject({ text: '5', colour: '#0000FF' })
    expect(formatNumber(5, '[Color10]0;0').colour).toBe('#008000')
  })
  it('S06 says where a character has to be repeated, and which widths to leave free', () => {
    const accounting = formatNumber(1234.5, '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)')
    expect(accounting).toMatchObject({ text: ' $1,234.50 ', fill: { at: 2, character: ' ' }, skips: [{ at: 0, like: '(' }, { at: 10, like: ')' }] })
    expect(formatNumber(0, '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)').text).toBe(' $-   ')
  })
})
describe('dates and times as Excel shows them', () => {
  it('S06 shows dates, with the day in 1900 that never was', () => expectShown([
    [46375, 'yyyy-mm-dd', '2026-12-19'], [46375, 'dddd, mmmm d', 'Saturday, December 19'], [46375, 'mmm-yy', 'Dec-26'], [46375, 'mmmmm', 'D'], [60, 'd mmm yyyy', '29 Feb 1900'], [61, 'd mmm yyyy', '1 Mar 1900'], [0, 'd/m/yyyy', '0/1/1900'], [46375, '[$-407]mmmm', 'Dezember'],
    [46375, '[$-F800]dddd, mmmm dd, yyyy', 'Saturday, December 19, 2026'],
  ]))
  it('S06 tells minutes from months, and rounds to the second that is shown', () => expectShown([
    [0.5, 'h:mm AM/PM', '12:00 PM'], [0.0034, 'h:mm', '0:04'], [0.25, 'h AM/PM', '6 AM'], [46375.75, 'm/d/yy h:mm', '12/19/26 18:00'], [0.999999, 'h:mm:ss', '0:00:00'], [1.5, '[h]:mm:ss', '36:00:00'], [0.0012345, 'mm:ss.00', '01:46.66'], [2.5, '[mm]', '3600'], [0.9999, 'hh:mm', '23:59'],
  ]))
  it('S01 shows a date in a workbook that counts from 1904, and refuses one before the first day', () => {
    expect(formatNumber(0, 'yyyy-mm-dd', { date1904: true }).text).toBe('1904-01-01')
    expect(formatNumber(-1, 'yyyy-mm-dd').impossible).toBe(true)
    expect(formatNumber(2958466, 'yyyy-mm-dd').impossible).toBe(true)
  })
  it('S06 reads each format once for a whole workbook', () => {
    const formats = new NumberFormats()
    const first = formats.code('0.00')
    expect(formats.code('0.00')).toBe(first)
    expect([formats.isDate('d-mmm-yy'), formats.isDate('0.0"d"'), formats.isDate('[Red]0.0')]).toEqual([true, false, false])
  })
})
