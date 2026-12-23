import { documents, readDocument, saveSnapshot, type DocumentEdit } from '@office/doc'
import { shelfContext } from '@office/draw'
import { child, elementsOf, everyElement, OfficePackage, type Element } from '@office/ooxml'
import { expect, it } from 'vitest'
import { good } from '../server/test-office.ts'
import { documentWith } from './tracked-document.ts'

const host = { context: shelfContext }
const holders: ReadonlySet<string> = new Set(['w:body', 'w:tc', 'w:hdr', 'w:ftr', 'w:footnote', 'w:endnote'])
const paragraph = (text: string): string => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`
const plain = (...texts: readonly string[]): string => texts.map(paragraph).join('')
const table = (...cells: readonly string[]): string =>
  `<w:tbl><w:tblPr/><w:tblGrid>${cells.map(() => '<w:gridCol w:w="3000"/>').join('')}</w:tblGrid><w:tr>${cells
    .map((inside) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${inside}</w:tc>`)
    .join('')}</w:tr></w:tbl>`
const from = (body: string): Uint8Array => saveSnapshot(readDocument(documentWith(body), 'Plan').doc)
const edited = (snapshot: Uint8Array, ...edits: readonly DocumentEdit[]): Uint8Array => {
  const file = documents.open(snapshot, host)
  good(file.edit(edits))
  return good(file.save())
}
const wordsOf = (snapshot: Uint8Array): readonly string[] =>
  (good(documents.open(snapshot, host).read({ what: 'content' })).text ?? []).map(({ text }) => text)
const filled = (words: readonly string[]): readonly string[] => words.filter((text) => text !== '')
const settled = (snapshot: Uint8Array, accept: boolean): readonly string[] =>
  wordsOf(edited(snapshot, { edit: 'reviewChanges', changes: 'all', accept }))
const textIn = (e: Element): string =>
  [...everyElement(e)]
    .filter(({ name }) => name === 'w:t' || name === 'w:delText')
    .flatMap(({ children }) => children.filter((c) => typeof c === 'string'))
    .join('')
const isTracked = (e: Element | undefined): boolean => (child(e, 'w:ins') ?? child(e, 'w:del')) !== undefined
const standing = (e: Element): readonly Element[] =>
  e.name === 'w:tr' && isTracked(child(e, 'w:trPr')) ? [] : [e, ...elementsOf(e).flatMap(standing)]
function trackedEnds(snapshot: Uint8Array): readonly string[] {
  const pack = OfficePackage.open(good(documents.open(snapshot, host).exportOffice()).bytes)
  return pack.paths
    .filter((path) => /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/.test(path))
    .flatMap((path) => pack.xml(path) ?? [])
    .flatMap(standing)
    .filter(({ name }) => holders.has(name))
    .flatMap((holder) => {
      const last = elementsOf(holder).findLast(({ name }) => name === 'w:p')
      return last !== undefined && isTracked(child(child(last, 'w:pPr'), 'w:rPr'))
        ? [`${holder.name}: ${textIn(last)}`]
        : []
    })
}
function outcome(left: Uint8Array, right: Uint8Array) {
  const { snapshot } = documents.trackComparison(left, right, host)
  return { ends: trackedEnds(snapshot), accepted: settled(snapshot, true), rejected: filled(settled(snapshot, false)) }
}
const wanted = (left: Uint8Array, right: Uint8Array) => ({
  ends: [],
  accepted: wordsOf(right),
  rejected: filled(wordsOf(left)),
})
const opening = 'Revenue grew strongly across every region this year.',
  hiring = 'Hiring starts again after the summer.',
  rent = 'Two offices close in March.',
  risk = 'Energy prices remain the largest risk.'

it('W01 leaves the last paragraph mark untracked when paragraphs are added at the end [cap:DO-61]', () => {
  for (const added of [[hiring], [hiring, rent, risk]]) {
    const [left, right] = [from(plain(opening)), from(plain(opening, ...added))]
    expect(outcome(left, right)).toEqual(wanted(left, right))
  }
})
it('W01 leaves the last paragraph mark untracked when paragraphs are removed at the end [cap:DO-61]', () => {
  for (const gone of [[hiring], [hiring, rent, risk]]) {
    const [left, right] = [from(plain(opening, ...gone)), from(plain(opening))]
    expect(outcome(left, right)).toEqual(wanted(left, right))
  }
})
it('W01 leaves the last paragraph mark untracked when the two documents end differently [cap:DO-61]', () => {
  for (const [before, after] of [
    [plain(opening), plain(hiring)],
    [plain(opening, hiring), plain(rent)],
    [plain(opening), plain(rent, risk)],
    [plain(opening, hiring), plain(opening, rent, risk)],
  ] as const) {
    const [left, right] = [from(before), from(after)]
    expect(outcome(left, right)).toEqual(wanted(left, right))
  }
})
it('W01 leaves the last paragraph mark untracked when either document ends with a table [cap:DO-61]', () => {
  const ending = plain(opening) + table(paragraph('North'), paragraph('10')) + '<w:p/>'
  for (const [before, after] of [
    [ending, plain(opening, hiring, rent)],
    [ending, ending.replace('<w:p/>', plain(hiring, rent))],
    [plain(opening, hiring), ending],
  ] as const) {
    const [left, right] = [from(before), from(after)]
    expect(outcome(left, right)).toEqual(wanted(left, right))
  }
})
it('W01 leaves the last paragraph mark of a cell untracked [cap:DO-61]', () => {
  const book = (...lines: readonly string[]): Uint8Array =>
    from(table(paragraph('North'), plain(...lines)) + paragraph(opening))
  for (const [left, right] of [
    [book('Ten staff'), book('Ten staff', hiring)],
    [book('Ten staff', hiring), book('Ten staff')],
  ] as const)
    expect(outcome(left, right)).toEqual(wanted(left, right))
})
it('W01 leaves the last paragraph mark of a header and a footnote untracked [cap:DO-61]', () => {
  const header = (...texts: readonly string[]): Uint8Array =>
      edited(from(plain(opening)), {
        edit: 'setHeaderFooter',
        section: 'all',
        kind: 'header',
        pages: 'all',
        content: texts.map((text) => ({ paragraph: text })),
      }),
    footnote = (more: string): Uint8Array => {
      const file = documents.open(from(plain(opening)), host)
      good(file.edit([{ edit: 'addFootnote', at: 'paragraph 1', text: 'Audited in March.' }]))
      const pack = OfficePackage.open(good(file.exportOffice()).bytes),
        path = 'word/footnotes.xml',
        text = pack.text(path) ?? ''
      expect(text).toMatch(/Audited in March\./)
      pack.setBytes(path, new TextEncoder().encode(text.replace(/(Audited in March\..*?<\/w:p>)/s, `$1${more}`)))
      return saveSnapshot(readDocument(pack.save(), 'Plan').doc)
    }
  for (const [left, right] of [
    [header('Draft'), header('Draft', hiring)],
    [header('Draft', hiring), header('Draft')],
    [footnote(''), footnote(paragraph(hiring))],
  ] as const)
    expect(outcome(left, right)).toEqual(wanted(left, right))
})
