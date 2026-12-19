import type { RawEdit } from '@office/core'
import { doc, openSnapshot, read, readDocument, saveSnapshot, writeDocument, type BlockId, type Doc } from '@office/doc'
import { checkPackage, OfficePackage, writeXml } from '@office/ooxml'
import { describe, expect, it } from 'vitest'
import { contentsFound } from './run-edits.ts'
import { contextFrom, did, openedFrom, settling, type OpenDocument } from './sample-document.ts'
import { documentWith } from './tracked-document.ts'
import { bothOrders, linesOf, startWith } from './two-authors.ts'
import { unlikePairs } from './unlike-pairs.ts'

const heading = (paragraph: string, level = 1) => ({ paragraph, named: `Heading ${level}` })
const start = startWith([{ edit: 'insertBlocks', where: 'start', blocks: [heading('Results'), heading('Retail', 2), { paragraph: 'Text about Retail' }, heading('Outlook'), { paragraph: 'The end' }] }, { edit: 'insertContents', where: 'start' }])
const idOf = (file: OpenDocument, text: string): string => file.reader.blocks.findLast((b) => b.kind === 'paragraph' && file.reader.inline(b.element).text === text)?.id ?? `no ${text}`
const shown = openedFrom(start), first = idOf(shown, 'Results\t?'), second = idOf(shown, 'Retail\t?'), last = idOf(shown, 'Outlook\t?'), text = idOf(shown, 'Text about Retail'), end = idOf(shown, 'The end'), results = idOf(shown, 'Results'), retail = idOf(shown, 'Retail')
const asked = (edit: RawEdit, file = openedFrom(start)): readonly string[] | string => { const made = file.request([edit], contextFrom('c'), settling); return 'refusal' in made ? made.refusal.message : linesOf(file) }
const contents = (file: OpenDocument): readonly string[] => linesOf(file).filter((l) => l.endsWith('\t?'))
const faults = (file: OpenDocument): readonly string[] => checkPackage(OfficePackage.open(writeDocument(file.reader).bytes)).map((f) => f.kind)
const comments = (file: OpenDocument): string => { const part = read(file.reader, { what: 'comments', place: undefined, after: undefined, limit: 50, role: 'editor' }); return JSON.stringify(part) }
const treeOf = (file: OpenDocument): string => writeXml(file.reader.tree(file.reader.main) ?? { name: '', attributes: {}, children: [] }, false)

describe('the lines of a table of contents', () => {
  it.each<readonly [string, RawEdit]>([
    ['another text', { edit: 'setText', at: second, text: 'Mine' }], ['a text in one part', { edit: 'setText', at: second, part: { from: 0, to: 2 }, text: 'x' }], ['a link', { edit: 'setHyperlink', at: second, to: 'https://example.com' }],
    ['a footnote', { edit: 'addFootnote', at: second, text: 'Note' }], ['a split', { edit: 'splitParagraph', at: second, offset: 2 }], ['a join', { edit: 'joinParagraphs', first: second }], ['a reference that leads to it', { edit: 'addReference', at: end, to: second }],
  ])('W09 say what the headings say, so one of them does not take %s', (_what, edit) => {
    expect(asked(edit)).toMatch(/line of a table of contents|part of a table of contents|Take all of it/)
  })
  it.each<readonly [string, RawEdit]>([
    ['put between them', { edit: 'insertBlocks', where: { after: first }, blocks: [{ paragraph: 'A remark' }] }], ['put before the last', { edit: 'insertBlocks', where: { before: last }, blocks: [{ paragraph: 'A remark' }] }], ['put between them as a chart', { edit: 'addChart', where: { after: second }, kind: 'line', data: { labels: ['A'], series: [{ name: 'One', values: [1] }] } }], ['moved between them', { edit: 'moveBlocks', blocks: [text], where: { after: second } }],
  ])('W09 are written anew as one, so nothing is %s', (_what, edit) => { expect(asked(edit)).toContain('Name a place before or after all of it') })
  it.each<readonly [string, RawEdit]>([['deleted', { edit: 'deleteBlocks', blocks: [second] }], ['moved', { edit: 'moveBlocks', blocks: [second], where: 'end' }]])('W09 are no lines alone, so one of them is not %s', (_what, edit) => { expect(asked(edit)).toContain('Take all of it, or none') })
  it('W09 have a place behind the last of them, which stands behind the whole table', () => {
    const file = openedFrom(start)
    expect(asked({ edit: 'insertBlocks', where: { after: last }, blocks: [{ paragraph: 'Behind' }] }, file)).toContain('Behind')
    did(file, [{ edit: 'insertBlocks', where: { before: results }, blocks: [heading('Preface')] }], contextFrom('d'))
    expect([contents(file), linesOf(file).includes('Behind'), faults(file)]).toEqual([['Preface\t?', 'Results\t?', 'Retail\t?', 'Outlook\t?'], true, []])
  })
  it('W01 are left out when a word is replaced everywhere, and follow their headings', () => {
    const file = openedFrom(start)
    did(file, [{ edit: 'replaceText', find: 'Retail', replacement: 'Shops' }], contextFrom('r'))
    expect(linesOf(file).filter((l) => /Retail|Shops/.test(l))).toEqual(['Shops\t?', 'Shops', 'Text about Shops'])
  })
  it('W06 keep their comments when the table is updated, and lose only the lines that go', () => {
    const file = openedFrom(start)
    did(file, [{ edit: 'addComment', at: `${last} "Outlook"`, text: 'On the last' }, { edit: 'addComment', at: `${second} "Retail"`, text: 'On the second' }], contextFrom('n'))
    did(file, [{ edit: 'updateContents', to: 1 }], contextFrom('o'))
    expect([contents(file), file.reader.margin.comments.some((c) => JSON.stringify(c).includes(last))]).toEqual([['Results\t?', 'Outlook\t?'], true])
    expect(comments(file)).toContain('On the last')
  })
  it('W09 keep a comment at its words when the heading gets more words before them', () => {
    const file = openedFrom(start)
    did(file, [{ edit: 'addComment', at: `${last} "Outlook"`, text: 'Here' }], contextFrom('n'))
    did(file, [{ edit: 'setText', at: idOf(file, 'Outlook'), part: { from: 0, to: 0 }, text: 'The new ' }], contextFrom('p'))
    expect(contents(file).at(-1)).toBe('The new Outlook\t?')
    expect(comments(file)).toContain(String.raw`paragraph 4 \"Outlook\"`)
  })
  it('E02 end their dots at one place, also when a heading comes while somebody else makes columns', () => {
    const numbered = startWith([{ edit: 'insertBlocks', where: 'start', blocks: [heading('Results')] }, { edit: 'setList', paragraphs: ['paragraph 1'], list: { numbers: '1.' } }, { edit: 'insertContents', where: 'start' }])
    const { one, other } = bothOrders(numbered, [{ edit: 'insertBlocks', where: 'end', blocks: [heading('Outlook')] }], [{ edit: 'setSection', section: 'section 1', columns: 2 }])
    expect([one, other].map((met) => (met.kind === 'both' ? new Set(treeOf(met.file).match(/<w:tab w:val="right"[^>]*>/g)).size : met.kind))).toEqual([1, 1])
  })
  it.each<readonly [string, RawEdit, RawEdit]>([
    ['a text becomes a heading while somebody else writes in it', { edit: 'setNamedStyle', name: 'Normal', headingLevel: 2 }, { edit: 'setText', at: text, part: { from: 0, to: 4 }, text: 'Words' }],
    ['a text becomes a heading while somebody else puts a footnote into it', { edit: 'setNamedStyle', name: 'Normal', headingLevel: 2 }, { edit: 'addFootnote', at: text, text: 'Note' }],
    ['a heading gets a number while somebody else updates the table', { edit: 'setList', paragraphs: [retail], list: { numbers: '1.' } }, { edit: 'updateContents' }],
    ['a text gets a number while somebody else updates the table', { edit: 'setList', paragraphs: [text], list: { numbers: '1.' } }, { edit: 'updateContents' }],
    ['a style gets a bullet while somebody else puts a second table', { edit: 'setNamedStyle', name: 'Normal', style: { bullet: { sign: '–' } } }, { edit: 'insertContents', where: { before: results } }],
  ])('E02 end the same in both orders when %s', (_what, one, other) => {
    for (const edit of [one, other]) expect('refusal' in openedFrom(start).request([edit], contextFrom('o'), settling)).toBe(false)
    expect(unlikePairs(start, [one], [other])).toEqual([])
  })
  it.each<readonly [string, RawEdit]>([['goes one level down', { edit: 'setList', paragraphs: [text], level: 2 }], ['is deleted', { edit: 'deleteBlocks', blocks: [text] }], ['is moved', { edit: 'moveBlocks', blocks: [text], where: 'end' }], ['is split', { edit: 'splitParagraph', at: text, offset: 4 }]])('E02 end the same in both orders when a numbered text before a numbered heading %s while somebody else updates the table', (_what, one) => {
    const file = openedFrom(start)
    did(file, [{ edit: 'setList', paragraphs: [results, text, idOf(file, 'Outlook')], list: { numbers: '1.' } }], contextFrom('n'))
    expect('refusal' in openedFrom(file.save()).request([one], contextFrom('o'), settling)).toBe(false)
    expect(unlikePairs(file.save(), [one], [{ edit: 'updateContents' }])).toEqual([])
  })
  it('E02 take a comment with them when their heading goes, and say so to the person who comments later', () => {
    const { one, other } = bothOrders(start, [{ edit: 'deleteBlocks', blocks: [retail] }], [{ edit: 'addComment', at: second, text: 'Why?' }])
    expect([one, other].map((met) => (met.kind === 'refused' ? met.reason : met.kind === 'both' ? met.file.reader.margin.comments.filter((c) => met.file.reader.addressOf(c.at) !== undefined).length : met.kind))).toEqual(['deleted', 0])
  })
  it('W06 begin with a heading that the choice of levels leaves in since', () => {
    const file = openedFrom(startWith([{ edit: 'insertBlocks', where: 'start', blocks: [heading('Preface', 2), heading('Results')] }, { edit: 'insertContents', where: 'end', to: 1 }]))
    expect(contents(file)).toEqual(['Results\t?'])
    did(file, [{ edit: 'updateContents', to: 2 }], contextFrom('u'))
    expect(contents(file)).toEqual(['Preface\t?', 'Results\t?'])
  })
  it('W06 are written alike by an update and by the change that leaves no heading', () => {
    const followed = openedFrom(startWith([{ edit: 'insertBlocks', where: 'start', blocks: [heading('Results'), { paragraph: 'Text' }] }, { edit: 'insertContents', where: 'start' }]))
    did(followed, [{ edit: 'deleteBlocks', blocks: [idOf(followed, 'Results')] }], contextFrom('e'))
    const before = treeOf(followed)
    did(followed, [{ edit: 'updateContents' }], contextFrom('f'))
    expect(treeOf(followed)).toBe(before)
  })
  const mark = (kind: string): string => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`, words = (said: string): string => `<w:r><w:t xml:space="preserve">${said}</w:t></w:r>`, code = (said: string): string => `<w:r><w:instrText xml:space="preserve"> ${said} </w:instrText></w:r>`
  const line = (name: string, said: string): string => `<w:hyperlink w:anchor="${name}">${words(said)}<w:r><w:tab/></w:r>${mark('begin')}${code(`PAGEREF ${name} \\h`)}${mark('separate')}${words('7')}${mark('end')}</w:hyperlink>`, titled = (id: number, name: string, said: string): string => `<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:bookmarkStart w:id="${id}" w:name="${name}"/>${words(said)}<w:bookmarkEnd w:id="${id}"/></w:p>`
  const opening = `${mark('begin')}${code('TOC \\o "1-3" \\h \\u')}${mark('separate')}`, headings = `${titled(1, '_Toc1', 'First')}${titled(2, '_Toc2', 'Second')}`
  const uploaded = (body: string): OpenDocument => openedFrom(doc.save(readDocument(documentWith(body), 'Up').doc))
  it('W09 follow the headings of an uploaded file when a bookmark stands around one of them, and keep it', () => {
    const file = uploaded(`<w:p><w:bookmarkStart w:id="8" w:name="mine"/>${opening}${line('_Toc1', 'First')}<w:bookmarkEnd w:id="8"/></w:p><w:p>${line('_Toc2', 'Second')}</w:p><w:p>${mark('end')}</w:p>${headings}`)
    did(file, [{ edit: 'setText', at: idOf(file, 'First'), text: 'New' }], contextFrom('v'))
    expect(linesOf(file).slice(0, 2)).toEqual(['New\t7', 'Second\t7'])
    expect([treeOf(file).split('w:name="mine"').length - 1, treeOf(file).split('<w:bookmarkEnd w:id="8"/>').length - 1, faults(file)]).toEqual([1, 1, []])
  })
  it('W09 keep a paragraph that Word left between them in an uploaded file', () => {
    const file = uploaded(`<w:p>${opening}${line('_Toc1', 'First')}</w:p><w:p>${words('A remark')}</w:p><w:p>${line('_Toc2', 'Second')}</w:p><w:p>${mark('end')}</w:p>${headings}`)
    did(file, [{ edit: 'setText', at: idOf(file, 'First'), text: 'New' }], contextFrom('w'))
    expect([linesOf(file).includes('A remark'), faults(file)]).toEqual([true, []])
  })
  it('E08 come back as they were, with their comments', () => {
    const file = openedFrom(start)
    did(file, [{ edit: 'addComment', at: second, text: 'Here' }], contextFrom('n'))
    const before = file.save(), done = did(file, [{ edit: 'deleteBlocks', blocks: [retail] }], contextFrom('x'))
    file.takeBack(done)
    expect(file.save()).toEqual(before)
  })
})

describe('a table of contents of another program, with lines that hold no field', () => {
  const run = (inside: string): string => `<w:r>${inside}</w:r>`, mark = (kind: string): string => run(`<w:fldChar w:fldCharType="${kind}"/>`), p = (inside: string): string => `<w:p>${inside}</w:p>`, words = (text: string): string => run(`<w:t>${text}</w:t>`)
  const body = [p(words('Before')), p(`${mark('begin')}${run('<w:instrText> TOC \\o "1-3" </w:instrText>')}${mark('separate')}${words('One')}`), p(words('Two')), p(words('Three')), p(mark('end')), p(words('After'))].join('')
  const changes: Readonly<Record<string, (file: Doc, id: (n: number) => BlockId) => void>> = {
    'a line is taken out': (file, id) => { file.take([id(2)]) }, 'a line is changed': (file, id) => { file.change(id(2), (e) => ({ ...e, children: [] })) }, 'a line is put in': (file, id) => { const line = file.find(id(5)); file.take([id(5)]); if (line !== undefined) file.put(file.body.id, id(2), [line]) },
    'a line goes to the end': (file, id) => { file.move([id(2)], file.body.id, id(5)) }, 'text before it goes': (file, id) => { file.take([id(0)]) }, 'text after it goes': (file, id) => { file.take([id(5)]) }, 'its end goes': (file, id) => { file.take([id(4)]) },
  }
  for (const [says, change] of Object.entries(changes)) it(`W06 is found as in a file that is opened again after ${says}`, () => {
    const { doc: file } = readDocument(documentWith(body), 'Uploaded'), ids = file.blocks.map((b) => b.id), id = (n: number): BlockId => { const found = ids[n]; if (found === undefined) throw new Error('No such paragraph'); return found }
    expect(contentsFound(file).split(' ').length).toBeGreaterThan(5)
    change(file, id)
    expect(contentsFound(file)).toBe(contentsFound(openSnapshot(saveSnapshot(file))))
  })
})
