import { readFile } from 'node:fs/promises'
import type { Refusal } from '@office/core'
import { readDocument } from '@office/doc'
import { loadFonts } from '@office/draw'
import { documents, picturePainter, spreadsheets, type Office, type Reply } from '@office/server'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { z } from 'zod'
import { documentWith, trackedBody } from '../documents/tracked-document.ts'
import { agentOf, company, good, holding, idIn, joins, listIn, makePlace, numberIn, openOffice, saying, type Caller, type Company, type Place } from './test-office.ts'

const fontFolder = new URL('../../../draw/fonts/', import.meta.url), Text = z.looseObject({ place: z.string(), text: z.string(), kind: z.string() })
const run = (text: string, look = ''): string => `<w:r>${look}<w:t xml:space="preserve">${text}</w:t></w:r>`
describe('a document on the real server', () => {
  let place: Place, office: Office, acme: Company
  beforeAll(async () => {
    place = await makePlace()
    const fonts = await loadFonts((file) => readFile(new URL(file, fontFolder))), first = openOffice(place), { port } = await first.listen({ port: 0 })
    await first.close()
    office = openOffice(place, { types: [documents(fonts), spreadsheets(fonts)], painter: await picturePainter(fontFolder), origin: `http://127.0.0.1:${port}` })
    await office.listen({ port })
    acme = await company(office, 'acme')
  }, 60_000)
  afterAll(async () => { await office.close(); await place.drop() })

  const report = async (who: Caller, title: string): Promise<string> => {
    const id = idIn(await who.do('create', { type: 'document', title, in: acme.shared }))
    await who.edit(id, [{ edit: 'insertBlocks', where: 'start', blocks: [{ paragraph: 'Results', named: 'Heading 1' }, { paragraph: 'Revenue grew 12% this year.' }, { table: { rows: [['USD million', '2026'], ['Retail', '48.2']] } }, { paragraph: 'Outlook', named: 'Heading 1' }, { paragraph: 'Nothing changes.' }] }])
    return id
  }
  const texts = async (who: Caller, id: string, more: Readonly<Record<string, unknown>> = {}): Promise<readonly string[]> => listIn(await who.read(id, more), 'text', Text).map((t) => t.text)
  const bytesAt = async (reply: Reply): Promise<Uint8Array> => {
    const answer = await fetch(idIn(reply, 'url'))
    expect(answer.status).toBe(200)
    return new Uint8Array(await answer.arrayBuffer())
  }
  const arrive = async (name: string, bytes: Uint8Array): Promise<string> => {
    const sent = await acme.boss.do('upload', { name, size: bytes.length })
    await fetch(idIn(sent, 'url'), { method: 'PUT', body: new Uint8Array(bytes), headers: { 'content-type': 'application/octet-stream' } })
    return idIn(sent, 'uploadId')
  }
  const opened = async (title: string, body: string): Promise<string> => idIn(await acme.boss.do('create', { type: 'document', title, from: await arrive(`${title}.docx`, documentWith(body)), in: acme.shared }))
  const send = (who: Caller, id: string, look: Reply, edits: readonly object[]): Promise<Reply | Refusal> =>
    who.send('edit', { id, changeId: who.changeId(), request: idIn(look, 'request'), seen: [idIn(look, 'seen')], reliedOn: [idIn(look, 'seen')], baseRevision: numberIn(look), edits })

  it('W01 makes a document, reads its headings with their pages, and edits the text under one of them', async () => {
    const id = await report(acme.boss, 'Report'), outline = await acme.boss.do('fetch', { id, what: 'outline' })
    expect(outline['outline']).toEqual(holding({ place: 'Outlook', title: 'Outlook (heading 1, page 1)' }))
    const done = await acme.boss.edit(id, [{ edit: 'replaceText', find: '12%', replacement: '14%' }, { edit: 'setTableCells', table: 'table 1', cells: 'B2', content: [['56.9']] }])
    expect(done['changes']).toEqual(holding({ place: 'paragraph 2', text: 'Revenue grew 14% this year.' }))
    expect(await texts(acme.boss, id, { place: 'Results' })).toEqual(['Results', 'Revenue grew 14% this year.', 'USD million | 2026\nRetail | 56.9'])
    expect((await acme.boss.read(id, { place: 'table 1 B2' }))['cells']).toEqual([[{ state: 'typed', value: '56.9' }]])
  })
  it('E08 undoes deleted paragraphs, and keeps what others did after it', async () => {
    const id = await report(acme.boss, 'Undone'), first = await acme.boss.edit(id, [{ edit: 'deleteBlocks', blocks: ['paragraph 2'] }])
    await acme.boss.edit(id, [{ edit: 'setText', at: 'Outlook, paragraph 1', text: 'Kept' }])
    const look = await acme.boss.read(id)
    expect(await acme.boss.send('undo', { of: [idIn(first, 'change')], changeId: acme.boss.changeId(), request: idIn(look, 'request'), seen: [idIn(look, 'seen')] })).toMatchObject({ status: 'done' })
    expect(await texts(acme.boss, id)).toEqual(['Results', 'Revenue grew 12% this year.', 'USD million | 2026\nRetail | 48.2', 'Outlook', 'Kept'])
  })
  it('E03 joins changes to two paragraphs from one base, and refuses two texts for one paragraph', async () => {
    const id = await report(acme.boss, 'Both'), ben = await joins(office, acme, 'ben', 'editor'), mine = await acme.boss.read(id, { place: 'paragraph 2' }), his = await ben.read(id, { place: 'Outlook, paragraph 1' }), also = await ben.read(id, { place: 'paragraph 2' })
    expect(await send(acme.boss, id, mine, [{ edit: 'setText', at: 'paragraph 2', text: 'Mine' }])).toMatchObject({ status: 'done' })
    expect(await send(ben, id, his, [{ edit: 'setText', at: 'Outlook, paragraph 1', text: 'His' }])).toMatchObject({ status: 'done' })
    expect(await send(ben, id, also, [{ edit: 'setText', at: 'paragraph 2', text: 'Other' }])).toMatchObject({ refused: 'changed_since' })
    expect(await texts(ben, id)).toEqual(['Results', 'Mine', 'USD million | 2026\nRetail | 48.2', 'Outlook', 'His'])
  })
  it('F03 takes a Word file with tracked changes, edits it and gives it back with the changes still in it', async () => {
    const id = await opened('Arrived', trackedBody), outline = await acme.boss.do('fetch', { id, what: 'outline' })
    expect(outline['outline']).toEqual(holding({ place: 'change 1', title: 'Tracked: deleted by Ann in paragraph 1: "10%"' }))
    await acme.boss.edit(id, [{ edit: 'reviewChanges', changes: ['change 1', 'change 2'], accept: true }, { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Added here' }] }])
    const full = readDocument(await bytesAt(await acme.boss.do('download', { id, format: 'office' })), 'x'), words = full.doc.blocks.map((b) => full.doc.inline(b.element).text)
    expect([words[0], words.at(-1), full.notes]).toEqual(['Revenue grew 12% this year.', 'Added here', holdingText('tracked changes')])
  })
  it('F04 refuses a damaged Word file with words that a person understands', async () => {
    expect(await acme.boss.send('create', { type: 'document', title: 'Broken', from: await arrive('Broken.docx', new TextEncoder().encode('not a document')), in: acme.shared, changeId: acme.boss.changeId() })).toMatchObject({ refused: 'invalid' })
  })
  it('W04 gives a picture of the page that a place is on, and the whole document as a pdf', async () => {
    const id = await report(acme.boss, 'Seen')
    await acme.boss.edit(id, [{ edit: 'insertBreak', where: { before: 'Outlook' }, kind: 'page' }])
    const outline = await acme.boss.do('fetch', { id, what: 'outline' })
    expect(outline['outline']).toEqual(holding({ place: 'Outlook', title: 'Outlook (heading 1, page 2)' }))
    expect((await bytesAt(await acme.boss.do('download', { id, format: 'png', place: 'Outlook' }))).slice(1, 4)).toEqual(new TextEncoder().encode('PNG'))
    expect((await bytesAt(await acme.boss.do('download', { id, format: 'pdf' }))).slice(0, 4)).toEqual(new TextEncoder().encode('%PDF'))
    expect(idIn(await acme.boss.do('fetch', { id, what: 'picture', place: 'page 2' }), 'picture').length).toBeGreaterThan(1_000)
    expect(await acme.boss.send('fetch', { id, what: 'picture', place: 'page 9' })).toMatchObject({ refused: 'invalid' })
  })
  it('W06 fills the page numbers of a table of contents in the file that leaves', async () => {
    const id = await report(acme.boss, 'Contents')
    await acme.boss.edit(id, [{ edit: 'insertBreak', where: { before: 'Outlook' }, kind: 'page' }, { edit: 'insertContents', where: 'start' }])
    const { doc } = readDocument(await bytesAt(await acme.boss.do('download', { id, format: 'office' })), 'x')
    expect(doc.blocks.slice(1, 3).map((b) => doc.inline(b.element).text)).toEqual(['Results\t1', 'Outlook\t2'])
  })
  it('L01 shows a number of a spreadsheet in a sentence, says when it changed, and takes the new one', async () => {
    const source = idIn(await acme.boss.do('create', { type: 'spreadsheet', title: 'Model', in: acme.shared })), id = await report(acme.boss, 'Linked')
    await acme.boss.edit(source, [{ edit: 'setCells', at: 'Sheet1!A1', values: [['Growth', 48.2]] }])
    good(await send(acme.boss, id, await acme.boss.read(id), [{ edit: 'linkTo', at: 'paragraph 2', part: { find: '12%' }, artifact: source, address: 'Sheet1!B1' }]))
    expect(await texts(acme.boss, id, { place: 'paragraph 2' })).toEqual(['Revenue grew 48.2 this year.'])
    await acme.boss.edit(source, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[51]] }])
    const trace = async (): Promise<unknown> => (await acme.boss.do('fetch', { id, what: 'trace', place: 'Results' }))['sources']
    await expect.poll(trace, { timeout: 10_000 }).toEqual(holding({ id: source, state: 'changed', value: '48.2' }))
    await acme.boss.edit(id, [{ edit: 'updateLinks', links: 'all' }])
    expect(await texts(acme.boss, id, { place: 'paragraph 2' })).toEqual(['Revenue grew 51 this year.'])
    expect(await trace()).toEqual(holding({ id: source, state: 'current' }))
  })
  it('L06 lists the numbers that have no source, and not the years', async () => {
    const id = await report(acme.boss, 'Open')
    expect((await acme.boss.do('fetch', { id, what: 'trace' }))['sources']).toEqual([expect.objectContaining({ place: 'paragraph 2', value: '12%' }), expect.objectContaining({ place: 'table 1 B2', value: '48.2' })])
    await acme.boss.edit(id, [{ edit: 'citeSource', at: 'paragraph 2 "12%"', web: 'https://example.com/report' }])
    expect((await acme.boss.do('fetch', { id, what: 'trace' }))['sources']).toEqual([expect.objectContaining({ place: 'table 1 B2' })])
  })
  it('P05 keeps hidden text, deleted words and comments from a viewer, in readings, searches and downloads', async () => {
    const id = await opened('Shown', `<w:p>${run('Open words.')}${run(' secretplan', '<w:rPr><w:vanish/></w:rPr>')}</w:p>${trackedBody}`), vic = await joins(office, acme, 'vic', 'viewer'), com = await joins(office, acme, 'com', 'commenter')
    await com.edit(id, [{ edit: 'addComment', at: 'paragraph 1', text: 'Why so short?' }])
    expect((await com.do('fetch', { id, what: 'comments' }))['comments']).toEqual(holding({ text: 'Why so short?', by: 'com', place: 'paragraph 1' }))
    expect((await texts(acme.boss, id))[0]).toBe('Open words. secretplan')
    expect((await texts(vic, id))[0]).toBe('Open words.')
    const agent = await agentOf(vic, true), seen = JSON.stringify([await agent.read(id), await com.read(id), await com.do('fetch', { id, what: 'outline' })])
    expect([seen.includes('secretplan'), seen.includes('10%'), seen.includes('Tracked')]).toEqual([false, false, false])
    expect((await vic.do('search', { query: 'secretplan' }))['results']).toEqual([])
    expect((await acme.boss.do('search', { query: 'secretplan' }))['results']).toEqual(holding({ id }))
    const clean = readDocument(await bytesAt(await vic.do('download', { id, format: 'office' })), 'x').doc
    expect([clean.margin.comments.length, clean.inline(clean.blocks[0]?.element ?? clean.body.container).text]).toEqual([0, 'Open words.'])
    expect(await com.tryEdit(id, [{ edit: 'setText', at: 'paragraph 1', text: 'x' }])).toMatchObject({ refused: 'not_allowed' })
  })
  it('T10 finds words in a document, and names the place', async () => {
    const id = await report(acme.boss, 'Searched')
    await acme.boss.edit(id, [{ edit: 'setText', at: 'Outlook, paragraph 1', text: 'Wintergreen forecast' }])
    expect((await acme.boss.do('search', { query: 'Wintergreen' }))['results']).toEqual(holding({ id, place: 'paragraph 4' }))
  })
  it('E07 compares two versions as words added and removed', async () => {
    const id = await report(acme.boss, 'Compared'), before = numberIn(await acme.boss.read(id))
    await acme.boss.edit(id, [{ edit: 'replaceText', find: '12%', replacement: 'almost 14%' }, { edit: 'deleteBlocks', blocks: ['Outlook, paragraph 1'] }])
    expect((await acme.boss.do('fetch', { id, what: 'comparison', since: before }))['differences']).toEqual([
      { place: 'paragraph 4', textBefore: 'Nothing changes.' }, { place: 'paragraph 2', textBefore: 'Revenue grew 12% this year.', textAfter: 'Revenue grew almost 14% this year.' },
    ])
  })
})
const holdingText = (part: string): unknown => expect.arrayContaining([saying(part)])
