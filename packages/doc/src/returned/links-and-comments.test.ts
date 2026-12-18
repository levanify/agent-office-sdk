import type { RawEdit } from '@office/core'
import { OfficePackage } from '@office/ooxml'
import { describe, expect, it } from 'vitest'
import { readDocument } from '../file/read-document.ts'
import { openSnapshot } from '../file/snapshot.ts'
import type { DocReader } from '../model/doc.ts'
import { doc } from '../public.ts'
import { links } from '../read/links-in.ts'
import { editedInOffice, madeDocument, report, taken, type OpenDocument, type Taken } from './made-documents.ts'
import { editedXml, type Habits } from './word-saves.ts'

const table = 'table 1', mine = madeDocument(doc, [
  ...report, { edit: 'linkTo', at: 'table 1 C2', part: { from: 0, to: 4 }, artifact: 'a_1', address: 'Model!C13' }, { edit: 'addComment', at: 'paragraph 3 "18.4%"', text: 'Is this right?' },
  { edit: 'addComment', at: 'table 1 B2', text: 'Check the cell' }, { edit: 'citeSource', at: 'paragraph 11', web: 'https://example.com/source' },
]), before = openSnapshot(mine)
const ways: Readonly<Record<string, Habits>> = { 'keeps our controls and parts': {}, 'drops our controls and parts': { controls: false, ownParts: false } }
const back = (change: (gave: Uint8Array) => Uint8Array, way?: Habits): Taken => taken(doc, mine, change, way)
const inOffice = (edits: readonly RawEdit[], name?: string) => (gave: Uint8Array): Uint8Array => editedInOffice(doc, gave, edits, name)
const firstComment = (gave: Uint8Array): string => readDocument(gave, 'Sample').doc.margin.comments[0]?.id ?? ''
const blockOf = (at: string): string => at.split(/[:/]/)[0] ?? ''
const linkedWords = (file: OpenDocument): readonly (readonly [string, string])[] => links(file.reader).map((l) => [l.address, l.shown])
const around = (reader: DocReader, at: string | undefined): string => { const e = reader.blocks.find((b) => b.id === blockOf(at ?? ''))?.element; return e === undefined ? '' : reader.inline(e).text }
const commentOn = (reader: DocReader, text: string): string => { const at = reader.margin.comments.find((c) => c.text === text)?.at ?? '', words = /:(\d+)-(\d+):/.exec(at); return words === null ? at : around(reader, at).slice(Number(words[1]), Number(words[2])) }

describe.each(Object.entries(ways))('F11 L03 what is connected, when Word %s', (_, way) => {
  const both = [['Model!C12', '48.2'], ['Model!C13', '48.2']]
  const stays: Readonly<Record<string, (gave: Uint8Array) => Uint8Array>> = {
    'nothing was changed': (gave) => gave, 'the words around it changed': inOffice([{ edit: 'replaceText', find: 'Net debt is', replacement: 'The net debt was' }]), 'its paragraph was moved': inOffice([{ edit: 'moveBlocks', blocks: ['paragraph 11'], where: 'start' }]),
    'its paragraph was moved and changed': inOffice([{ edit: 'moveBlocks', blocks: ['paragraph 11'], where: 'start' }, { edit: 'replaceText', find: 'end of June', replacement: 'end of July' }]), 'its paragraph was split': inOffice([{ edit: 'splitParagraph', at: 'paragraph 11', before: 'at the end' }]),
    'its paragraph was joined to the one above': inOffice([{ edit: 'joinParagraphs', first: 'paragraph 10' }]), 'a row was put above its row': inOffice([{ edit: 'insertTableRows', table, before: 2, content: [['Online', '1.0', '2.0']] }]),
    'its row was renamed and moved down': (gave) => editedXml(gave, (xml) => { const rows = xml.match(/<w:tr[ >].*?<\/w:tr>/gs) ?? [], row = rows[1] ?? ''; return xml.replace(row, '').replace(rows[2] ?? '', (found) => `${found}${row.replace('Retail', 'Retail and online')}`) }),
  }
  it.each(Object.entries(stays))('F11 L03 keeps every link, comment and source on its own place when %s', (_name, change) => {
    const { told, file } = back(change, way)
    expect(told.asks).toEqual([])
    expect(linkedWords(file).toSorted(([a], [b]) => (a < b ? -1 : 1))).toEqual(both)
    expect(file.reader.margin.sources).toEqual(before.margin.sources)
    expect(commentOn(file.reader, 'Is this right?')).toBe('18.4%')
    expect(commentOn(file.reader, 'Check the cell')).toBe(commentOn(before, 'Check the cell'))
    const net = around(file.reader, file.reader.margin.links.find((l) => l.address === 'Model!C12')?.at)
    expect(net).toMatch(/[Nn]et debt (is|was) 48\.2/)
  })
  it('F11 L03 asks about a linked number that somebody typed over, and no longer calls it linked', () => {
    const { told, file } = back((gave) => editedXml(gave, (xml) => xml.replace(/(Net debt is .*?)48\.2/s, '$151.0')), way)
    expect(told.asks.map((a) => a.shownAt)).toEqual(['paragraph 11'])
    expect(linkedWords(file)).toEqual([['Model!C13', '48.2']])
    expect(file.reader.blocks.some((b) => b.kind === 'paragraph' && file.reader.inline(b.element).text.includes('Net debt is 51.0 million'))).toBe(true)
  })
  it('F11 L03 asks about everything that was connected to a place that is gone', () => {
    const paragraph = back(inOffice([{ edit: 'deleteBlocks', blocks: ['paragraph 11'], linksMayGo: true }]), way), row = back(inOffice([{ edit: 'deleteTableRows', table, rows: [2], linksMayGo: true }]), way)
    expect(paragraph.told.asks.map((a) => a.shownAt)).toEqual(['paragraph 11', 'paragraph 11'])
    expect(row.told.asks.map((a) => a.shownAt)).toEqual(['table 1 C2', 'table 1 B2'])
    expect([linkedWords(paragraph.file), linkedWords(row.file)]).toEqual([[['Model!C13', '48.2']], [['Model!C12', '48.2']]])
  })
  it('F11 L03 asks which of two rows that are the same was meant when one was added beside a linked one', () => {
    const alike = madeDocument(doc, [{ edit: 'insertBlocks', where: 'start', blocks: [{ table: { content: [['Name', 'Value'], ['Other', '48.2'], ['Total', '48.2']], headingRows: 1 } }] }, { edit: 'linkTo', at: 'table 1 B2', part: { from: 0, to: 4 }, artifact: 'a_1', address: 'Model!C13' }])
    const added = taken(doc, alike, inOffice([{ edit: 'insertTableRows', table, before: 2, content: [['Other', '48.2']] }]), way), apart = taken(doc, alike, inOffice([{ edit: 'insertTableRows', table, before: 2, content: [['Another', '48.2']] }]), way)
    expect([added.told.asks.map((a) => a.shownAt), apart.told.asks]).toEqual([['table 1 row 2'], []])
    expect(linkedWords(apart.file)).toEqual([['Model!C13', '48.2']])
  })
  it('F11 moves a comment along with its words, and puts it on the paragraph when its words are gone', () => {
    const along = back(inOffice([{ edit: 'replaceText', find: 'Margins widened', replacement: 'In short, margins did widen' }]), way), gone = back((gave) => editedXml(gave, (xml) => xml.replace('18.4%', 'a new high')), way)
    expect(commentOn(along.file.reader, 'Is this right?')).toBe('18.4%')
    expect(around(gone.file.reader, gone.file.reader.margin.comments.find((c) => c.text === 'Is this right?')?.at)).toContain('a new high')
  })
})
describe('F11 comments that were written in Word', () => {
  it('F11 takes over a new comment, a reply, other words and a closed comment under the name of the writer', () => {
    const { told, file } = back((gave) => inOffice([{ edit: 'addComment', at: 'paragraph 1 "second quarter"', text: 'Which year?' }, { edit: 'replyToComment', comment: firstComment(gave), text: 'It is' }, { edit: 'resolveComment', comment: firstComment(gave), open: false }], 'Jo Word')(gave)), { comments } = file.reader.margin, added = comments.find((c) => c.text === 'Which year?')
    expect(told.notes).toEqual([])
    expect([added?.byName, commentOn(file.reader, 'Which year?')]).toEqual(['Jo Word', 'second quarter'])
    expect(comments.find((c) => c.text === 'Is this right?')).toMatchObject({ open: false, replies: [{ byName: 'Jo Word', text: 'It is' }] })
  })
  it('F11 removes a comment that was deleted in Word, and keeps all of them with a note when the file lost every one', () => {
    const without = (many: 'one' | 'all') => (gave: Uint8Array): Uint8Array => {
      const id = many === 'all' ? '\\w+' : /<w:commentRangeStart w:id="(\w+)"/.exec(OfficePackage.open(gave).text('word/document.xml') ?? '')?.[1] ?? '', marks = new RegExp(`<w:comment(RangeStart|RangeEnd|Reference) w:id="${id}"/>`, 'g'), said = new RegExp(`<w:comment [^>]*w:id="${id}".*?</w:comment>`, 'gs')
      return editedXml(editedXml(gave, (xml) => xml.replaceAll(marks, '')), (xml) => xml.replaceAll(said, ''), 'word/comments.xml')
    }, one = back(without('one')), all = back(without('all'))
    expect(one.file.reader.margin.comments.map((c) => c.text)).toEqual(['Check the cell'])
    expect(all.file.reader.margin.comments).toHaveLength(2)
    expect(all.told.notes.join(' ')).toContain('comments')
  })
})
