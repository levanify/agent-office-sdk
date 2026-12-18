import { describe, expect, it } from 'vitest'
import { formulaAt, valueAt } from '../file/made-file.ts'
import { openSnapshot } from '../file/snapshot.ts'
import { atNine, calculated, contextOf, done, openSheet, type OpenSheet } from './on-the-rich-workbook.ts'

const rich = calculated(), ask = (file: OpenSheet, edit: string, input: Readonly<Record<string, unknown>>): ReturnType<OpenSheet['request']> => file.request([{ edit, ...input }], contextOf(), atNine)

describe('replacing words in cells', () => {
  it('S01 keeps formulas and numbers when it is told to leave them', () => {
    const file = openSheet(rich)
    done(ask(file, 'replaceText', { find: 'revenue', replacement: 'Sales', matchCase: false, formulas: 'leave' }))
    const book = openSnapshot(file.save())
    expect(['Revenue!A1', 'Revenue!A7', 'Revenue!B7', 'Deals!F2'].map((a) => valueAt(book, a))).toEqual(['Sales, $ in millions', 'Sales', 300, 340])
    expect(formulaAt(book, 'Deals!F2')).toBe('Revenue!C7')
  })
  it('S01 changes formulas only when asked, and calculates them', () => {
    const file = openSheet(rich), tried = ask(file, 'replaceText', { find: 'C7', replacement: 'B7' })
    expect('refusal' in tried && `${tried.refusal.refused}: ${tried.refusal.message}`).toMatch(/^would_change_formulas: \d+ formulas hold "C7", such as Revenue!.*"formulas": "leave"/u)
    done(ask(file, 'replaceText', { find: 'C7', replacement: 'B7', formulas: 'change', in: ['Deals'] }))
    const book = openSnapshot(file.save())
    expect([formulaAt(book, 'Deals!F2'), valueAt(book, 'Deals!F2'), formulaAt(book, 'Revenue!C12')]).toEqual(['Revenue!B7', 300, 'C7-C11'])
  })
  it('S01 looks at letters and whole words as asked', () => {
    const file = openSheet(rich), words = { at: 'Revenue!J1', values: [['cost'], ['Costs'], ['cost cost']] }
    done(ask(file, 'setCells', words))
    done(ask(file, 'replaceText', { find: 'cost', replacement: 'x', in: ['Revenue!J1:J3'], wholeWords: true, matchCase: false }))
    const book = openSnapshot(file.save())
    expect(['J1', 'J2', 'J3'].map((a) => valueAt(book, `Revenue!${a}`))).toEqual(['x', 'Costs', 'x x'])
  })
})

describe('a link on a cell', () => {
  it('S28 shows its address in an empty cell, looks like a link, and looks plain when it is taken away', () => {
    const file = openSheet(rich), look = (): unknown => { const book = openSnapshot(file.save()), found = book.find('Revenue!J2'), cell = found?.sheet.cell(found.area.fromRow, found.area.fromColumn); return cell === undefined ? undefined : book.style(cell.style).font.underline }
    done(ask(file, 'setHyperlink', { at: 'Revenue!J2', to: 'mailto:team@example.com' }))
    expect([valueAt(openSnapshot(file.save()), 'Revenue!J2'), look()]).toEqual(['team@example.com', 'single'])
    done(ask(file, 'setHyperlink', { at: 'Revenue!J2', to: null }))
    expect([file.reader.sheets[0]?.parts.links.length, look()]).toEqual([1, 'none'])
  })
  for (const to of ['javascript:alert(1)', 'file:///etc/passwd', 'data:text/html,x', 'vbscript:x']) it(`S28 does not lead to ${to}, which could run something`, () => {
    const tried = ask(openSheet(rich), 'setHyperlink', { at: 'Revenue!J2', to })
    expect('refusal' in tried && tried.refusal.message).toContain('Others could run something')
  })
})
