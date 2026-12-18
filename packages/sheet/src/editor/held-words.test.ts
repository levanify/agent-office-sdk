import { expect, it } from 'vitest'
import { contextOf, done, atNine, openSheet, calculated } from '../changing/on-the-rich-workbook.ts'
import { writtenWorkbook } from '../calculator/written-workbook.ts'
import { holdWords, shapeOf, wordsNow } from './held-words.ts'

const opened = () => {
  const file = openSheet(calculated(writtenWorkbook({ sheets: { Plan: { A1: 1, A2: 2, A3: 3, C5: 5 }, 'Own plan': { A1: 1 } } }))), { reader } = file, [home] = reader.sheets
  if (home === undefined) throw new Error('No sheet')
  let made = 0
  return { reader, home, change: (...edits: readonly { readonly edit: string; readonly [field: string]: unknown }[]): void => { done(file.request(edits, contextOf('u_2', `x${++made}`), atNine)) } }
}

it('S02 the references of a half typed formula follow their cells, and everything else stays as it was typed', () => {
  const { reader, home, change } = opened()
  const texts = ['=A2+SUM($A$2:A3)*', '=sum(a2 , "A2", Plan!$A3', "='Own plan'!A1&A:A&2:3", '=LOG10(A3)+A2A', 'A2 is a text', '', '=+', '=A2:']
  const held = texts.map((text) => holdWords(reader, home, text))
  expect(held.map((one) => wordsNow(reader, home, one).text)).toEqual(texts)
  change({ edit: 'insertRows', before: 'Plan!2', count: 10 }, { edit: 'renameSheet', sheet: 'Own plan', name: 'Other' })
  expect(held.map((one) => wordsNow(reader, home, one).text)).toEqual(['=A12+SUM($A$12:A13)*', '=sum(A12 , "A2", Plan!$A13', '=Other!A1&A:A&12:13', '=LOG10(A13)+A2A', 'A2 is a text', '', '=+', '=A12:'])
  change({ edit: 'deleteRows', rows: ['Plan!12'] })
  expect(wordsNow(reader, home, held[0] ?? holdWords(reader, home, '')).text).toBe('=#REF!+SUM($A$12:A12)*')
})
it('S02 the caret stays between the same letters when a reference gets longer', () => {
  const { reader, home, change } = opened(), held = holdWords(reader, home, '=A2+A3+1')
  change({ edit: 'insertRows', before: 'Plan!1', count: 100 })
  const { text, at } = wordsNow(reader, home, held)
  expect(text).toBe('=A102+A103+1')
  expect(Array.from({ length: 9 }, (_, i) => `${text.slice(0, at(i))}|${text.slice(at(i))}`)).toEqual(['|=A102+A103+1', '=|A102+A103+1', '=A|102+A103+1', '=A102|+A103+1', '=A102+|A103+1', '=A102+A|103+1', '=A102+A103|+1', '=A102+A103+|1', '=A102+A103+1|'])
})
it('S06 the shape of a file changes when addresses change, and not when numbers do', () => {
  const { reader, change } = opened(), before = shapeOf(reader)
  change({ edit: 'setCells', at: 'Plan!A1', values: [[7]] })
  expect(shapeOf(reader)).toBe(before)
  change({ edit: 'insertColumns', before: 'Plan!B', count: 1 })
  expect(shapeOf(reader)).not.toBe(before)
})
