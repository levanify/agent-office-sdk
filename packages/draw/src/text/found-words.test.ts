import { describe, expect, it } from 'vitest'
import { foundWords } from './found-words.ts'

const found = (text: string, find: string, matchCase = false, wholeWords = false): readonly string[] => foundWords(text, { find, matchCase, wholeWords }).map(({ from, to }) => `${from}-${to} ${text.slice(from, to)}`)

describe('finding words', () => {
  it('W01 D07 gives the places in the text as it is, also behind letters that grow when they are made small', () => {
    expect(found('İ TAX 123', 'tax')).toEqual(['2-5 TAX'])
    expect(found('İİ İstanbul', 'i')).toEqual([])
    expect(found('ΟΔΟΣ οδος', 'οδοσ')).toEqual(['0-4 ΟΔΟΣ', '5-9 οδος'])
    expect(found('Straße STRASSE', 'strasse')).toEqual(['7-14 STRASSE'])
  })
  it('W01 D07 finds whole words beside signs, accents and letters outside the first plane', () => {
    expect(found('tax, taxes (tax) tax_1 𝒙tax', 'tax', false, true)).toEqual(['0-3 tax', '12-15 tax'])
    expect(found('Tax tax', 'tax', true, true)).toEqual(['4-7 tax'])
  })
  it('W01 D07 never cuts a sign in half, and finds nothing twice', () => {
    expect(found('😀😁', '\ud83d')).toEqual([])
    expect(found('aaaa', 'aa')).toEqual(['0-2 aa', '2-4 aa'])
    expect(found('abc', '')).toEqual([])
  })
})
