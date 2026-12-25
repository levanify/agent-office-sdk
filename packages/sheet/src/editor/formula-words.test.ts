import { formatOfFormula } from './dated-formulas.ts'
import { expect, it } from 'vitest'
import {
  bracketsAt,
  callAt,
  closedBrackets,
  inputNow,
  referencesInText,
  suggestionsAt,
  turnFixed,
  wordsIn,
} from './formula-words.ts'

const kinds = (text: string): string =>
  wordsIn(text)
    .filter((w) => w.kind !== 'space')
    .map((w) => `${w.kind}:${w.text}`)
    .join(' ')
it('S24 tells references, functions, names and texts apart, also while a formula is not finished', () => {
  expect(kinds('=SUM(A1:B2, rate)&"x""y"')).toBe(
    'mark:= function:SUM open:( reference:A1:B2 comma:, name:rate close:) mark:& text:"x""y"',
  )
  expect(kinds("='My sheet'!$A$1*Data!B:B")).toBe("mark:= reference:'My sheet'!$A$1 mark:* reference:Data!B:B")
  expect(kinds('=LOG10(')).toBe('mark:= function:LOG10 open:(')
  expect(kinds('=IF(A1="abc')).toBe('mark:= function:IF open:( reference:A1 mark:= text:"abc')
  expect(kinds('=Sales[Net]+XFE1+#N/A')).toBe('mark:= name:Sales[Net] mark:+ name:XFE1 mark:+ error:#N/A')
  expect(kinds('A1')).toBe('')
})
it('S24 gives one colour to one reference, wherever it stands', () => {
  expect(referencesInText(wordsIn('=A1+B2*$A$1')).map((r) => r.colour)).toEqual([0, 1, 0])
})
it('S24 turns a reference from moving to fixed and back, as F4 does', () => {
  const turn = (text: string, from = text.length, to = from): string => {
    const t = turnFixed(text, from, to)
    return t === undefined ? text : text.slice(0, t.start) + t.text + text.slice(t.end)
  }
  let text = '=B2*A1'
  const seen = [0, 1, 2, 3].map(() => (text = turn(text)))
  expect(seen).toEqual(['=B2*$A$1', '=B2*A$1', '=B2*$A1', '=B2*A1'])
  expect(turn('=Data!A1:B2')).toBe('=Data!$A$1:$B$2')
  expect(turn('=SUM(A:A)', 6)).toBe('=SUM($A:$A)')
  expect(turn('=A1+rate+B2', 0, 11)).toBe('=$A$1+rate+$B$2')
  expect(turn('=rate')).toBe('=rate')
})
it('S24 says which input of which function is being typed', () => {
  const at = (text: string): string => {
    const call = callAt(wordsIn(text), text.length)
    return call === undefined ? '' : `${call.help.name} ${inputNow(call)}`
  }
  expect(at('=IF(A1,')).toBe('IF 1')
  expect(at('=IF(SUM(A1,B1,C1')).toBe('SUM 2')
  expect(at('=IF(SUM(A1,B1),')).toBe('IF 1')
  expect(at('=IF((A1+')).toBe('IF 0')
  expect(at('=A1')).toBe('')
})
it('S24 finds the other bracket, offers names, and closes what is open', () => {
  expect(bracketsAt(wordsIn('=A((1)+2)'), 9)?.map((w) => w.start)).toEqual([2, 8])
  expect(suggestionsAt(wordsIn('=SUMI'), 5, [])?.list.map((s) => s.text)).toEqual(['SUMIF', 'SUMIFS'])
  expect(suggestionsAt(wordsIn('=Gro'), 4, ['GrossMargin'])?.list.map((s) => s.text)).toEqual([
    'GROUPBY',
    'GROWTH',
    'GrossMargin',
  ])
  expect(
    suggestionsAt(wordsIn('=SUM(Dea'), 8, ['Deals', 'Deals[Buyer]', 'Deals[Value]'])?.list.map((s) => s.text),
  ).toEqual(['Deals'])
  expect(
    suggestionsAt(wordsIn('=SUM(Deals['), 11, ['Deals', 'Deals[Buyer]', 'Deals[Value]'])?.list.map((s) => s.text),
  ).toEqual(['Deals[Buyer]', 'Deals[Value]'])
  expect(suggestionsAt(wordsIn('=A1'), 3, [])).toBeUndefined()
  expect(closedBrackets('=SUM(A1,(B1')).toBe('=SUM(A1,(B1))')
  expect(closedBrackets('=A1&"x')).toBe('=A1&"x"')
})

it('S06 gives a typed formula a date format only when its whole result is a day or a time [cap:SH-32]', () => {
  const formats = (dayFirst: boolean, ...formulas: string[]) =>
    formulas.map((one) => formatOfFormula(one, { format: 'General', date1904: false, dayFirst, year: 2026 }))
  expect(formats(true, '=TODAY()', '=date(YEAR(A1),1,1)+7', '=NOW()', '=TIME(9,0,0)')).toEqual([
    'd/m/yyyy',
    'd/m/yyyy',
    'd/m/yyyy h:mm',
    'h:mm AM/PM',
  ])
  expect(formats(false, '=TODAY() - 1')).toEqual(['m/d/yyyy'])
  expect(
    formats(
      true,
      '=TODAY()-A1',
      '=YEAR(TODAY())',
      '=TODAY()+1&""',
      '="TODAY()"',
      'TODAY()',
      '=TODAY',
      '=DATE(2026,1,1',
    ),
  ).toEqual(Array.from({ length: 7 }, () => undefined))
})
