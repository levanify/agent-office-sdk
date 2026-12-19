import { OpenArtifact, type RawEdit, type Role } from '@office/core'
import { changeFor, doc, documentPages, openSnapshot, read, snapshotFor, writeDocument, writeOffice, type Doc, type DocReader } from '@office/doc'
import { bytesOfText, elementsOf, withAttributes, type Element } from '@office/ooxml'
import { loadFonts } from '@office/draw'
import { readFile } from 'node:fs/promises'
import { describe, expect, it } from 'vitest'
import { cell, changedIn, code, does, from, inRun, mark, opened, p, picture, rewritten, row, run, table, vanish, withPart } from './document-xml.ts'
import { everythingReached } from './everything-reached.ts'
import type { OpenDocument } from './sample-document.ts'
import { documentWith } from './tracked-document.ts'

const everyone: readonly Role[] = ['viewer', 'commenter']
const reached = (file: OpenDocument): string => everyone.map((role) => everythingReached(file.reader, role)).join('\n')
const told = (file: OpenDocument, ...edits: readonly RawEdit[]): string => { const done = does(file, ...edits); return JSON.stringify(everyone.map((role) => changeFor(done, role, file.reader))) }
const drawnIn = async (d: DocReader): Promise<string> => { const pages = documentPages(d, await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))); return JSON.stringify(Array.from({ length: pages.count }, (_, i) => pages.page(i).instructions)) }
const withStyle = (body: string, style: string): OpenDocument => opened(rewritten(from(body), 'word/styles.xml', (text) => text.replace('</w:styles>', `${style}</w:styles>`)))
const twoRows = (look: string, about = ''): string => table(row(cell(p(run('SECRET'))) + cell(p(run('10')))) + row(cell(p(run('ABC'))) + cell(p(run('20')))), `<w:tblStyle w:val="Gone"/>${look}${about}`)
const tableStyle = (inside: string): string => `<w:style w:type="table" w:customStyle="1" w:styleId="Gone"><w:name w:val="Gone"/>${inside}</w:style>`
const png = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAgAAAAECAIAAAA8r+mnAAAAFUlEQVR4nGNQ8I/HihgGu4RC/H9sCAD6W0HxCqz0nwAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0))
const withPicture = (body: string, path = 'word/media/image1.png', bytes = png, type = 'image/png'): OpenDocument => opened(withPart(documentWith(body), path, bytes, type, { id: 'rIdPic', kind: 'image' }))

describe('a copy for others holds only what is drawn', () => {
  it('P11 leaves out words that the style of a table hides, also in a live change', async () => {
    const file = withStyle(twoRows('') + p(run('Last')), tableStyle(`<w:rPr>${vanish}</w:rPr>`))
    expect(reached(file)).not.toContain('SECRET')
    expect(await drawnIn(file.reader)).not.toContain('SECRET')
    expect(told(file, { edit: 'setText', at: 'table 1 A1', text: 'SECRET2' })).not.toContain('SECRET2')
  })
  it('P11 leaves out words that the style hides in one part of a table', () => {
    const only = (part: string, look: string): string => reached(withStyle(twoRows(look) + p(run('Last')), tableStyle(`<w:tblStylePr w:type="${part}"><w:rPr>${vanish}</w:rPr></w:tblStylePr>`)))
    expect(only('firstRow', '<w:tblLook w:val="0020" w:firstRow="1"/>')).not.toContain('SECRET')
    expect(only('firstCol', '<w:tblLook w:val="0080" w:firstColumn="1"/>')).not.toMatch(/SECRET|ABC/)
    expect(only('band1Horz', '<w:tblLook w:val="0000" w:noHBand="0"/>')).not.toContain('SECRET')
    expect(only('lastRow', '<w:tblLook w:val="0040" w:lastRow="1"/>')).toContain('SECRET')
  })
  it('P11 L06 takes away the source of words that were taken away', () => {
    const file = from(p(run('Open'), run('SECRET', vanish)) + p(run('Last')))
    does(file, { edit: 'citeSource', at: 'paragraph 1 "SECRET"', web: 'https://example.com/', quote: 'SECRET', note: 'confidential' })
    const before = file.save(), done = does(file, { edit: 'setText', at: 'paragraph 1', text: 'Open' })
    expect(reached(file)).not.toMatch(/SECRET|confidential/)
    expect(file.reader.margin.sources).toEqual([])
    file.takeBack(done)
    expect(file.save()).toEqual(before)
  })
  it('P11 L06 forgets the link of a number that is partly hidden', () => {
    const file = from(p(run('Net USD')) + p(run('Last')))
    does(file, { edit: 'linkTo', at: 'paragraph 1', part: { from: 4, to: 4 }, artifact: 'a_hidden', address: 'Model!C12' })
    const halves = (e: Element): Element => ({ ...e, children: e.children.flatMap((c) => (typeof c === 'string' ? [c] : c.name === 'w:r' ? [withText(c, '4', false), withText(c, '8.2', true)] : [c.name === 'w:sdtContent' ? halves(c) : c])) })
    const hidden = changedIn(file, 0, (e) => ({ ...e, children: e.children.map((c) => (typeof c !== 'string' && c.name === 'w:sdt' ? halves(c) : c)) }))
    expect(openSnapshot(snapshotFor(hidden.reader, 'viewer')).margin.links).toEqual([])
    expect(reached(hidden)).not.toMatch(/48\.2|a_hidden|C12/)
  })
  it('P11 sends no words that came and went within one request', () => {
    const file = from(p(run('A')) + p(run('B')) + p(run('C')))
    expect(told(file, { edit: 'setText', at: 'paragraph 1', text: 'SECRET' }, { edit: 'deleteBlocks', blocks: ['paragraph 1'] })).not.toContain('SECRET')
    expect(told(file, { edit: 'setHyperlink', at: 'paragraph 1', to: 'https://example.com/SECRET' }, { edit: 'setHyperlink', at: 'paragraph 1', to: null })).not.toContain('SECRET')
    expect(told(file, { edit: 'citeSource', at: 'paragraph 1', web: 'https://example.com/SECRET' }, { edit: 'removeSource', at: 'paragraph 1' })).not.toContain('SECRET')
  })
  it('P11 T04 does not write in a cell that another one covers, and says which', () => {
    const file = from(table(row(cell(p(run('A'))) + cell(p(run('B')))) + row(cell(p(run('C'))) + cell(p(run('D'))))) + p(run('Last')))
    does(file, { edit: 'mergeTableCells', table: 'table 1', cells: 'A1:A2', merge: true })
    const said = file.request([{ edit: 'setText', at: 'table 1 A2', text: 'SECRET' }], { ids: { next: () => 'x1' }, author: 'u_one', authorName: 'One', now: '2026-12-18T10:00:00.000Z' }, undefined)
    expect('refusal' in said ? said.refusal.message : '').toContain('A1')
  })
  it('P11 leaves out words in a cell that another one covers', async () => {
    const file = from(table(row(cell(p(run('Open')), '<w:vMerge w:val="restart"/>') + cell(p(run('B')))) + row(cell(p(run('SECRET')), '<w:vMerge/>') + cell(p(run('D'))))) + p(run('Last')))
    expect(await drawnIn(file.reader)).not.toContain('SECRET')
    expect(reached(file)).not.toContain('SECRET')
  })
  it('P11 W06 shows no words of a hidden row in a reference', async () => {
    const file = from(p(run('See: ')) + table(row(cell(p(run('SECRET'))) + cell(p(run('10'))), '<w:hidden/>') + row(cell(p(run('ABC'))) + cell(p(run('20'))))) + p(run('Last')))
    expect(await drawnIn(file.reader)).not.toContain('SECRET')
    const done = file.request([{ edit: 'addReference', at: 'paragraph 1', to: 'table 1 A1 paragraph 1' }], { ids: { next: () => 'x1' }, author: 'u_one', authorName: 'One', now: '2026-12-18T10:00:00.000Z' }, undefined)
    expect('refusal' in done || !file.reader.inline(file.reader.paragraphs[0] ?? elementsOf(file.reader.body.container)[0] ?? { name: '', attributes: {}, children: [] }).text.includes('SECRET')).toBe(true)
    expect(reached(file)).not.toContain('SECRET')
  })
  it.each([
    ['its place', picture('rIdPic', { about: 'name="Picture" descr="SECRET"', anchor: 'hidden="1"' })],
    ['its name', picture('rIdPic', { about: 'name="Picture" descr="SECRET" hidden="1"' })],
    ['its text', picture('rIdPic', { about: 'name="Picture" descr="SECRET"' }).replace('<w:r>', `<w:r><w:rPr>${vanish}</w:rPr>`)],
  ])('P11 draws and gives no picture that %s hides', async (_what, hidden) => {
    const file = withPicture(p(run('Open'), hidden) + p(run('Last')))
    expect(await drawnIn(file.reader)).not.toContain('"media"')
    expect(reached(file)).not.toContain('SECRET')
    expect(openSnapshot(snapshotFor(file.reader, 'viewer')).paths.filter((path) => path.includes('media'))).toEqual([])
  })
  it('P11 gives no words that a picture of lines hides', () => {
    const svg = '<svg xmlns="http://www.w3.org/2000/svg" width="80" height="40"><rect width="80" height="40" fill="blue"/><text style="display:none">SECRET</text></svg>'
    expect(reached(withPicture(p(run('Open'), picture('rIdPic')) + p(run('Last')), 'word/media/image1.svg', bytesOfText(svg), 'image/svg+xml'))).not.toContain('SECRET')
  })
  it('P11 forgets a footnote that says it is a normal one', () => {
    const file = from(p(run('ABC')) + p(run('Last')))
    does(file, { edit: 'addFootnote', at: 'paragraph 1', text: 'SECRET' })
    const normal = opened(rewritten(file, 'word/footnotes.xml', (text) => text.replace(/<w:footnote (?=[^>]*w:id="[1-9])/, '<w:footnote w:type="normal" ')))
    expect(reached(normal)).toContain('SECRET')
    does(normal, { edit: 'setText', at: 'paragraph 1', text: 'XYZ' })
    expect(reached(normal)).not.toContain('SECRET')
  })
  it('P11 forgets the header of a first page that only another section has', () => {
    const file = from(p(run('ABC')) + p(run('XYZ')))
    does(file, { edit: 'insertBreak', where: { after: 'paragraph 1' }, kind: 'section' })
    const [first] = file.reader.sections
    if (first === undefined) throw new Error('No section')
    does(file, { edit: 'setHeaderFooter', kind: 'header', pages: 'first', section: 'section 1', content: [{ paragraph: 'SECRET' }] }, { edit: 'setHeaderFooter', kind: 'header', pages: 'first', section: 'section 2', content: [{ paragraph: 'public' }] })
    const bare = (e: Element): Element => ({ ...e, children: e.children.flatMap((c) => (typeof c === 'string' ? [c] : c.name === 'w:titlePg' ? [] : [c.name === 'w:pPr' || c.name === 'w:sectPr' ? bare(c) : c])) }), full = openSnapshot(file.save())
    full.change(first.id, bare)
    const seen = reached(new OpenArtifact<DocReader, Doc>(doc, doc.save(full)))
    expect(seen).not.toContain('SECRET')
    expect(seen).toContain('public')
  })
  it('P11 L07 warns of no number that is hidden', () => {
    const file = from(p(run('Net USD')) + p(run('Last')))
    does(file, { edit: 'linkTo', at: 'paragraph 1', part: { from: 4, to: 4 }, artifact: 'a_hidden', address: 'Model!C12' })
    const gone = (e: Element): Element => ({ ...e, children: e.children.map((c) => (typeof c === 'string' ? c : c.name === 'w:r' ? withText(c, '48.2', true) : gone(c))) })
    const hidden = changedIn(file, 0, (e) => ({ ...e, children: e.children.map((c) => (typeof c !== 'string' && c.name === 'w:sdt' ? gone(c) : c)) })), full = openSnapshot(hidden.save()), [link] = full.margin.links
    if (link === undefined) throw new Error('No link')
    full.putLink(link.id, { ...link, state: 'changed' })
    const warns = (copy: 'full' | 'clean' | 'numbers'): number => { const left = writeOffice(full, { copy, format: 'office', place: undefined }); return 'notCurrent' in left ? left.notCurrent.length : -1 }
    expect([warns('full'), warns('clean'), warns('numbers')]).toEqual([1, 0, 0])
  })
  it.each([
    ['a hidden number of a row of numbers', p(run('Open'), ...[mark('begin'), code(' SEQ SECRET '), mark('separate'), '<w:t>2</w:t>', mark('end')].map((x) => inRun(x, vanish)))],
    ['the same in a simple field', p(run('Open'), `<w:fldSimple w:instr=" SEQ SECRET ">${run('2', vanish)}</w:fldSimple>`)],
    ['what a form field said at first', p(inRun(mark('begin', '<w:ffData><w:name w:val="SECRET"/><w:textInput><w:default w:val="SECRET"/></w:textInput></w:ffData>')), inRun(code(' FORMTEXT ')), inRun(mark('separate')), run('PUBLIC'), inRun(mark('end')))],
    ['a note that only the file holds', `<w:p>${run('abc')}<!--SECRET--></w:p>`],
    ['a name that only the file holds', p('<w:bookmarkStart w:id="4" w:name="SECRET"/>', run('abc'), '<w:bookmarkEnd w:id="4"/>')],
    ['what nobody knows', `<w:p xmlns:z="urn:SECRET" z:SECRET="SECRET">${run('abc')}<z:SECRET>SECRET</z:SECRET></w:p>`],
    ['words where a number belongs', p('<w:pPr><w:jc w:val="SECRET"/><w:spacing w:after="SECRET"/></w:pPr>', run('abc'))],
    ['words between elements', `<w:p>SECRET${run('abc')}</w:p>`],
    ['the date behind a part of a date', p(`<w:sdt><w:sdtPr><w:date w:fullDate="2031-07-09T00:00:00Z"><w:dateFormat w:val="yyyy 'SECRET'"/></w:date></w:sdtPr><w:sdtContent>${run('2031')}</w:sdtContent></w:sdt>`)],
    ['a hidden part of an equation', p(run('Open'), '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:phant><m:phantPr><m:show m:val="0"/></m:phantPr><m:e><m:r><m:t>SECRET</m:t></m:r></m:e></m:phant></m:oMath>')],
    ['the colour words of a field', p(inRun(mark('begin')), inRun(code(' PAGE \\# "0;\'SECRET\'" ')), inRun(mark('separate')), run('1'), inRun(mark('end')))],
  ])('P11 keeps back %s', (_what, body) => {
    expect(reached(from(body + p(run('Last'))))).not.toMatch(/SECRET|2031-07-09/)
  })
  it.each(['https://files.example.com/SECRET.png?key=xyz', 'https://files.example.com/SECRET?key=xyz', 'file:///home/SECRET/plan.docx', 'C:\\Plans\\SECRET.png', 'See https://files.example.com/a/SECRET.png#part'])('P11 gives no address as the name of a picture, such as %s', (address) => {
    expect(reached(withPicture(p(run('Open'), picture('rIdPic', { about: `name="${address}" descr="${address}"` })) + p(run('Last'))))).not.toMatch(/SECRET|key=xyz/)
  })
  it('P11 leaves out styles and lists that nothing uses, and what others call them', () => {
    const style = (id: string, name: string): string => `<w:style w:type="paragraph" w:customStyle="1" w:styleId="${id}"><w:name w:val="${name}"/><w:aliases w:val="SECRET"/></w:style>`
    const file = withStyle(p('<w:pPr><w:pStyle w:val="Shown"/></w:pPr>', run('abc')) + p(run('Last')), style('Shown', 'Our words') + style('Other', 'SECRET plan')), seen = reached(file)
    expect(seen).not.toContain('SECRET')
    expect(seen).toContain('Our words')
  })
  it('W18 gives a picture its own name when another relation has that name', () => {
    const pack = withPart(documentWith(p(run('Open'), picture('rIdPic')) + p(`<w:hyperlink r:id="rIdPicture1">${run('A link')}</w:hyperlink>`) + p(run('Last'))), 'word/media/image1.png', png, 'image/png', { id: 'rIdPic', kind: 'image' })
    const file = opened(pack), full = openSnapshot(file.save())
    full.relate(full.main, 'rIdPicture1', { type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink', target: 'https://example.com/', external: true })
    const seen = openSnapshot(snapshotFor(full, 'viewer')), relations = seen.part(full.main)?.relations ?? [], ids = relations.map((r) => r.id)
    expect(new Set(ids).size).toBe(ids.length)
    expect(writeDocument(full, { copy: 'clean' }).bytes.length).toBeGreaterThan(0)
    expect(everythingReached(full, 'viewer')).toContain(`w:hyperlink r:id=\\"${relations.find((r) => r.target === 'https://example.com/')?.id ?? 'none'}`)
  })
})
function withText(run: Element, text: string, hidden: boolean): Element {
  const t = withAttributes({ name: 'w:t', attributes: {}, children: [text] }, {})
  return { ...run, children: [...(hidden ? [{ name: 'w:rPr', attributes: {}, children: [{ name: 'w:vanish', attributes: {}, children: [] }] }] : []), t] }
}
