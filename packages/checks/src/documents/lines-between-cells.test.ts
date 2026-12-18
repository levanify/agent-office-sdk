import { readFile } from 'node:fs/promises'
import { OpenArtifact, type RawEdit } from '@office/core'
import { doc, documentPages, type Doc, type DocReader } from '@office/doc'
import { loadFonts, type FontBook, type Instruction } from '@office/draw'
import { beforeAll, describe, expect, it } from 'vitest'
import { contextFrom, did, type OpenDocument } from './sample-document.ts'

const fontFolder = new URL('../../../draw/fonts/', import.meta.url), flat = (all: readonly Instruction[]): readonly Instruction[] => all.flatMap((i) => ('inside' in i ? flat(i.inside) : [i]))
const red = { colour: '#FF0000', width: 1 }, blue = { colour: '#0000FF', width: 1 }, thick = { colour: '#0000FF', width: 3 }
const cells = (where: string, borders: Readonly<Record<string, typeof red | 'none'>>): RawEdit => ({ edit: 'setTableCells', table: 'table 1', cells: where, style: { borders } })
const pairs = [['B1', 'bottom', 'B2', 'top'], ['B2', 'top', 'B1', 'bottom'], ['A2', 'right', 'B2', 'left'], ['B2', 'left', 'A2', 'right']] as const

describe('the line between two cells', () => {
  let fonts: FontBook, people = 0
  beforeAll(async () => { fonts = await loadFonts((file) => readFile(new URL(file, fontFolder))) })
  const made = (...edits: readonly RawEdit[]): OpenDocument => {
    const file = new OpenArtifact<DocReader, Doc>(doc, doc.empty('Lines'))
    did(file, [{ edit: 'insertBlocks', where: 'start', blocks: [{ table: { content: [['a', 'b', 'c'], ['d', 'e', 'f'], ['g', 'h', 'i']] } }] }], contextFrom('l'))
    for (const edit of edits) did(file, [edit], contextFrom(`l${++people}`))
    return file
  }
  const drawn = (file: OpenDocument, colour: string): number => flat(documentPages(file.reader, fonts).page(0)?.instructions ?? []).filter((i) => 'stroke' in i && JSON.stringify(i.stroke).toUpperCase().includes(colour)).length

  it.each(pairs)('W03 draws the line that was asked for last, %s %s and then %s %s', (first, side, then, other) => {
    expect([drawn(made(cells(first, { [side]: blue })), '0000FF'), drawn(made(cells(first, { [side]: blue })), 'FF0000')]).toEqual([1, 0])
    const thinner = made(cells(first, { [side]: thick }), cells(then, { [other]: red }))
    expect([drawn(thinner, 'FF0000'), drawn(thinner, '0000FF')]).toEqual([1, 0])
    expect(drawn(made(cells(first, { [side]: thick }), cells(then, { [other]: 'none' })), '0000FF')).toBe(0)
  })
  it('W03 does so under a merged cell, beside one, and for new rows and columns', () => {
    const merged = { edit: 'mergeTableCells', table: 'table 1', cells: 'A2:B3', merge: true }, under = made({ ...merged, cells: 'A1:A2' }, cells('A3', { top: thick }), cells('A1', { bottom: red })), beside = made(merged, cells('C2:C3', { left: thick }), cells('A2', { right: red }))
    expect([drawn(under, 'FF0000'), drawn(under, '0000FF')]).toEqual([1, 0])
    expect([drawn(beside, 'FF0000') > 0, drawn(beside, '0000FF')]).toEqual([true, 0])
    const rows = made(cells('A2', { top: thick }), { edit: 'insertTableRows', table: 'table 1', before: 2, content: [[{ text: 'new', borders: { bottom: red } }]] }), columns = made(cells('B1', { left: thick }), { edit: 'insertTableColumns', table: 'table 1', before: 2, content: [[{ text: 'new', borders: { right: red } }]] })
    expect([drawn(rows, 'FF0000'), drawn(rows, '0000FF')]).toEqual([1, 1])
    expect([drawn(columns, 'FF0000'), drawn(columns, '0000FF')]).toEqual([1, 1])
  })
  it('E03 gives the old line back when the new one is taken back', () => {
    const file = made(cells('B2', { top: blue })), done = did(file, [cells('B1', { bottom: red })], contextFrom('u'))
    expect([drawn(file, 'FF0000'), drawn(file, '0000FF')]).toEqual([1, 0])
    file.takeBack(done)
    expect([drawn(file, 'FF0000'), drawn(file, '0000FF')]).toEqual([0, 1])
  })
})
