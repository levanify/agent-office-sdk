import type { RawEdit } from '@office/core'
import { expect, it } from 'vitest'
import { atNine, calculated, contextOf, done, openSheet, type OpenSheet } from '../changing/on-the-rich-workbook.ts'
import { changedPlaces } from './changed-places.ts'

const context = contextOf()
const notesOf = (file: OpenSheet, edit: RawEdit): readonly string[] => {
  const recorded = done(file.request([edit], context, undefined))
  file.settle(atNine)
  return changedPlaces(file.reader, recorded, { read: new Set(), most: 20 }).notes
}
const ruled = (rule: object): OpenSheet => {
  const file = openSheet(calculated())
  done(file.request([{ edit: 'setInputRule', range: 'Revenue!P1:P9', rule }], context, undefined))
  return file
}
it('S25 tells an agent that a number it wrote breaks the rule of its cell, and what the cell takes', () => {
  const notes = notesOf(ruled({ allow: 'formula', formula: '=P1>0' }), {
    edit: 'setCells',
    at: 'Revenue!P1',
    values: [[-1], [5], [-2]],
  }).join(' ')
  expect(notes).toContain('Revenue!P1')
  expect(notes).toContain('Revenue!P3')
  expect(notes).toContain('P3>0')
  expect(notes).not.toContain('Revenue!P2')
})
it('S25 tells it for a copy and for a result too, and keeps quiet when nothing breaks a rule', () => {
  const file = ruled({ allow: 'wholeNumber', is: 'between', value: 1, and: 10 })
  expect(notesOf(file, { edit: 'setCells', at: 'Revenue!P1', values: [[3]] })).toEqual([])
  expect(notesOf(file, { edit: 'setCells', at: 'Revenue!P2', values: [['=P1*5']] }).join(' ')).toContain('Revenue!P2')
  expect(notesOf(file, { edit: 'setCells', at: 'Revenue!R1', values: [[70]] })).toEqual([])
  expect(
    notesOf(file, { edit: 'copyCells', from: 'Revenue!R1', to: 'Revenue!P5', what: 'values' }).join(' '),
  ).toContain('Revenue!P5')
  expect(notesOf(file, { edit: 'setStyle', range: 'Revenue!P5', font: { bold: true } })).toEqual([])
})
it('S25 tells it when a word is not in the list of the cell', () => {
  const file = ruled({ allow: 'list', from: ['Monthly', 'Quarterly'] })
  expect(notesOf(file, { edit: 'setCells', at: 'Revenue!P1', values: [['Daily']] }).join(' ')).toContain('Revenue!P1')
})
it('N10 tells it when a circular calculation does not settle', () => {
  const file = openSheet(calculated())
  done(file.request([{ edit: 'setCalculation', loops: true, loopCount: 20 }], context, undefined))
  expect(notesOf(file, { edit: 'setCells', at: 'Revenue!R1', values: [['=S1+1', '=R1+1']] }).join(' ')).toContain(
    'has not settled after 20 rounds, so do not trust Revenue!R1:S1',
  )
  expect(notesOf(file, { edit: 'setCells', at: 'Revenue!R1', values: [['=S1/2', '=R1/2+1']] })).toEqual([
    'Revenue!R1:S1 are part of a circular calculation, which has settled because loops are on. If you did not mean a circle, change the formulas',
  ])
})
it('N10 names a circle that has no result because loops are off', () => {
  expect(
    notesOf(openSheet(calculated()), { edit: 'setCells', at: 'Revenue!R1', values: [['=S1+1', '=R1*0.5']] }).join(' '),
  ).toContain('Circular formulas: Revenue!R1:S1 depend on each other')
})
