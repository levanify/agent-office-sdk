import { describe, expect, it } from 'vitest'
import { writtenWorkbook } from '../calculator/written-workbook.ts'
import { saveSnapshot } from '../file/snapshot.ts'
import { contextOf, done, openSheet, type OpenSheet } from './on-the-rich-workbook.ts'
import { valueIn } from './reading-values.ts'

const christmas = 46_381, context = contextOf(), at = (day: number) => ({ now: `2026-12-${day}T09:00:00`, fresh: 'no' }) as const
const open = (bytes = saveSnapshot(writtenWorkbook({ sheets: { S: {} } }))): OpenSheet => openSheet(bytes)
const type = (file: OpenSheet, address: string, value: string | number, day: number) => done(file.request([{ edit: 'setCells', at: `S!${address}`, values: [[value]] }], context, at(day)))
const b1 = (file: OpenSheet): unknown => valueIn(file.reader, 'S!B1')

describe('the day that TODAY means', () => {
  it('N25 goes back with undo, and is the same in a copy and after opening again', () => {
    const file = open()
    type(file, 'A1', 1, 19)
    type(file, 'B1', '=A1+TODAY()', 19)
    const copy = open(file.save()), before = b1(file), moved = done(file.request([{ edit: 'recalculate' }], context, at(25)))
    copy.replay(moved)
    expect([before, b1(file), b1(copy)]).toEqual([christmas - 5, christmas + 1, christmas + 1])
    const reopened = open(file.save())
    expect([file, copy, reopened].map((each) => { const typed = type(each, 'A1', 5, 28), now = b1(each); each.takeBack(typed); return now })).toEqual([christmas + 5, christmas + 5, christmas + 5])
    const back = done(file.accept(moved.undo, at(28), {}, 'undo', [moved.resultsBefore]))
    copy.replay(back)
    expect([b1(file), b1(copy)]).toEqual([before, before])
    type(copy, 'A1', 2, 28)
    expect(b1(copy)).toBe(christmas - 4)
  })
  it('N25 takes the day it is when the first formula asks for it', () => {
    const file = open()
    type(file, 'B1', '=TODAY()', 19)
    type(file, 'B1', 3, 25)
    type(file, 'B1', '=TODAY()', 25)
    expect(b1(file)).toBe(christmas)
  })
  it('N25 goes back through several days, and not past a day that came since', () => {
    const file = open()
    type(file, 'B1', '=TODAY()', 19)
    const first = done(file.request([{ edit: 'recalculate' }], context, at(22))), second = done(file.request([{ edit: 'recalculate' }], context, at(25)))
    const back = done(file.accept([...second.undo, ...first.undo], at(28), {}, 'undo', [second.resultsBefore, first.resultsBefore]))
    expect(b1(file)).toBe(christmas - 6)
    file.takeBack(back)
    expect(b1(file)).toBe(christmas)
    done(file.accept(first.undo, at(28), {}, 'undo', [first.resultsBefore]))
    expect(b1(file)).toBe(christmas)
  })
})
