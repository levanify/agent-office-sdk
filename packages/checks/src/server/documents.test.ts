import { judgeDocumentLinks, report } from './document-links.ts'
import { judgeUpdatedLinks } from './linked-values.ts'
import { texts, bytesAt, send } from './reading-artifacts.ts'
import { readFile } from 'node:fs/promises'
import { readDocument } from '@office/doc'
import { loadFonts } from '@office/draw'
import { documents, picturePainter, spreadsheets, type Office } from '@office/server'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { z } from 'zod'
import { documentWith, trackedBody } from '../documents/tracked-document.ts'
import {
  agentOf,
  company,
  good,
  holding,
  idIn,
  joins,
  listIn,
  makePlace,
  numberIn,
  openOffice,
  saying,
  type Caller,
  type Company,
  type Place,
} from './test-office.ts'

const fontFolder = new URL('../../../draw/fonts/', import.meta.url)
const run = (text: string, look = ''): string => `<w:r>${look}<w:t xml:space="preserve">${text}</w:t></w:r>`
function tracePayload(reply: Readonly<Record<string, unknown>>) {
  const envelope = new Set(['request', 'seen', 'generation'])
  return JSON.stringify(
    Object.fromEntries(Object.entries(reply).filter(([key, value]) => !envelope.has(key) || typeof value !== 'string')),
  )
}
it('P05 detects hidden trace values in payload fields even with matching transport identifiers [cap:ACTION-FETCH]', () => {
  const envelope = { request: 'work88', seen: 'token88', generation: 'g88' }
  expect(tracePayload({ ...envelope, sources: ['Seen 77'] })).not.toContain('88')
  expect(tracePayload({ ...envelope, sources: [{ value: 88 }] })).toContain('88')
  expect(tracePayload({ ...envelope, extra: 'Unseen 88' })).toContain('88')
})
describe('a document on the real server', () => {
  let place: Place, office: Office, acme: Company
  beforeAll(async () => {
    place = await makePlace()
    const fonts = await loadFonts((file) => readFile(new URL(file, fontFolder))),
      first = openOffice(place),
      { port } = await first.listen({ port: 0 })
    await first.close()
    office = openOffice(place, {
      types: [documents(fonts), spreadsheets(fonts)],
      painter: await picturePainter(fontFolder),
      origin: `http://127.0.0.1:${port}`,
    })
    await office.listen({ port })
    acme = await company(office, 'acme')
  }, 60_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })

  const arrive = async (name: string, bytes: Uint8Array): Promise<string> => {
    const sent = await acme.boss.do('upload', { name, size: bytes.length })
    await fetch(idIn(sent, 'url'), {
      method: 'PUT',
      body: new Uint8Array(bytes),
      headers: { 'content-type': 'application/octet-stream' },
    })
    return idIn(sent, 'uploadId')
  }
  const opened = async (title: string, body: string): Promise<string> =>
    idIn(
      await acme.boss.do('create', {
        type: 'document',
        title,
        from: await arrive(`${title}.docx`, documentWith(body)),
        in: acme.shared,
      }),
    )

  it('W03 tells in the reply to an edit that its table is wider than the page now', async () => {
    const me = await agentOf(acme.boss),
      id = await report(acme, me, 'Wide')
    const fits = await me.edit(id, [{ edit: 'setTableLayout', table: 'table 1', columnWidths: [100, 100] }]),
      wide = await me.edit(id, [
        { edit: 'setTableLayout', table: 'table 1', columnWidths: [400, 400], mayBeWider: true },
      ])
    expect(
      [fits, wide].map((reply) => listIn(reply, 'errors', z.object({ place: z.string(), error: z.string() }))),
    ).toEqual([[], [{ place: 'table 1', error: 'Wider than the page' }]])
  })
  it('W01 makes a document, reads its headings with their pages, and edits the text under one of them', async () => {
    const id = await report(acme, acme.boss, 'Report'),
      outline = await acme.boss.do('fetch', { id, what: 'outline' })
    expect(outline['outline']).toEqual(holding({ place: 'Outlook', title: 'Outlook (heading 1, page 1)' }))
    const done = await acme.boss.edit(id, [
      { edit: 'replaceText', find: '12%', replacement: '14%' },
      { edit: 'setTableCells', table: 'table 1', cells: 'B2', content: [['56.9']] },
    ])
    expect(done['changes']).toEqual(holding({ place: 'paragraph 2', text: 'Revenue grew 14% this year.' }))
    expect(await texts(acme.boss, id, { place: 'Results' })).toEqual([
      'Results',
      'Revenue grew 14% this year.',
      'USD million | 2026\nRetail | 56.9',
    ])
    expect((await acme.boss.read(id, { place: 'table 1 B2' }))['cells']).toEqual([[{ state: 'typed', value: '56.9' }]])
  })
  it('E08 undoes deleted paragraphs, and keeps what others did after it', async () => {
    const id = await report(acme, acme.boss, 'Undone'),
      first = await acme.boss.edit(id, [{ edit: 'deleteBlocks', blocks: ['paragraph 2'] }])
    await acme.boss.edit(id, [{ edit: 'setText', at: 'Outlook, paragraph 1', text: 'Kept' }])
    const look = await acme.boss.read(id)
    expect(
      await acme.boss.send('undo', {
        of: [idIn(first, 'change')],
        changeId: acme.boss.changeId(),
        request: idIn(look, 'request'),
        seen: [idIn(look, 'seen')],
      }),
    ).toMatchObject({ status: 'done' })
    expect(await texts(acme.boss, id)).toEqual([
      'Results',
      'Revenue grew 12% this year.',
      'USD million | 2026\nRetail | 48.2',
      'Outlook',
      'Kept',
    ])
  })
  it('E03 joins changes to two paragraphs from one base, and refuses two texts for one paragraph', async () => {
    const id = await report(acme, acme.boss, 'Both'),
      ben = await joins(office, acme, 'ben', 'editor'),
      mine = await acme.boss.read(id, { place: 'paragraph 2' }),
      his = await ben.read(id, { place: 'Outlook, paragraph 1' }),
      also = await ben.read(id, { place: 'paragraph 2' })
    expect(await send(acme.boss, id, mine, [{ edit: 'setText', at: 'paragraph 2', text: 'Mine' }])).toMatchObject({
      status: 'done',
    })
    expect(await send(ben, id, his, [{ edit: 'setText', at: 'Outlook, paragraph 1', text: 'His' }])).toMatchObject({
      status: 'done',
    })
    expect(await send(ben, id, also, [{ edit: 'setText', at: 'paragraph 2', text: 'Other' }])).toMatchObject({
      refused: 'changed_since',
    })
    expect(await texts(ben, id)).toEqual(['Results', 'Mine', 'USD million | 2026\nRetail | 48.2', 'Outlook', 'His'])
  })
  it('F03 takes a Word file with tracked changes, edits it and gives it back with the changes still in it', async () => {
    const id = await opened('Arrived', trackedBody),
      outline = await acme.boss.do('fetch', { id, what: 'outline' })
    expect(outline['outline']).toEqual(
      holding({ place: 'change 1', title: 'Tracked: deleted by Ann in paragraph 1: "10%"' }),
    )
    await acme.boss.edit(id, [
      { edit: 'reviewChanges', changes: ['change 1', 'change 2'], accept: true },
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Added here' }] },
    ])
    const full = readDocument(await bytesAt(await acme.boss.do('download', { id, format: 'office' })), 'x'),
      words = full.doc.blocks.map((b) => full.doc.inline(b.element).text)
    expect([words[0], words.at(-1), full.notes]).toEqual([
      'Revenue grew 12% this year.',
      'Added here',
      holdingText('tracked changes'),
    ])
  })
  it('F04 refuses a damaged Word file with words that a person understands', async () => {
    expect(
      await acme.boss.send('create', {
        type: 'document',
        title: 'Broken',
        from: await arrive('Broken.docx', new TextEncoder().encode('not a document')),
        in: acme.shared,
        changeId: acme.boss.changeId(),
      }),
    ).toMatchObject({ refused: 'invalid' })
  })
  it('W04 gives a picture of the page that a place is on, and the whole document as a pdf', async () => {
    const id = await report(acme, acme.boss, 'Seen')
    await acme.boss.edit(id, [{ edit: 'insertBreak', where: { before: 'Outlook' }, kind: 'page' }])
    const outline = await acme.boss.do('fetch', { id, what: 'outline' })
    expect(outline['outline']).toEqual(holding({ place: 'Outlook', title: 'Outlook (heading 1, page 2)' }))
    expect(
      (await bytesAt(await acme.boss.do('download', { id, format: 'png', place: 'Outlook' }))).slice(1, 4),
    ).toEqual(new TextEncoder().encode('PNG'))
    expect((await bytesAt(await acme.boss.do('download', { id, format: 'pdf' }))).slice(0, 4)).toEqual(
      new TextEncoder().encode('%PDF'),
    )
    expect(
      idIn(await acme.boss.do('fetch', { id, what: 'picture', place: 'page 2' }), 'picture').length,
    ).toBeGreaterThan(1_000)
    expect(await acme.boss.send('fetch', { id, what: 'picture', place: 'page 9' })).toMatchObject({
      refused: 'invalid',
    })
  })
  it('W06 fills the page numbers of a table of contents in the file that leaves', async () => {
    const id = await report(acme, acme.boss, 'Contents')
    await acme.boss.edit(id, [
      { edit: 'insertBreak', where: { before: 'Outlook' }, kind: 'page' },
      { edit: 'insertContents', where: 'start' },
    ])
    const { doc } = readDocument(await bytesAt(await acme.boss.do('download', { id, format: 'office' })), 'x')
    expect(doc.blocks.slice(1, 3).map((b) => doc.inline(b.element).text)).toEqual(['Results\t1', 'Outlook\t2'])
  })
  it('L01 shows a number of a spreadsheet in a sentence, says when it changed, and takes the new one', async () => {
    const source = idIn(await acme.boss.do('create', { type: 'spreadsheet', title: 'Model', in: acme.shared })),
      id = await report(acme, acme.boss, 'Linked')
    await acme.boss.edit(source, [{ edit: 'setCells', at: 'Sheet1!A1', values: [['Growth', 48.2]] }])
    good(
      await send(acme.boss, id, await acme.boss.read(id), [
        { edit: 'linkTo', at: 'paragraph 2', part: { find: '12%' }, artifact: source, address: 'Sheet1!B1' },
      ]),
    )
    expect(await texts(acme.boss, id, { place: 'paragraph 2' })).toEqual(['Revenue grew 48.2 this year.'])
    await acme.boss.edit(source, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[51]] }])
    const trace = async (): Promise<unknown> =>
      (await acme.boss.do('fetch', { id, what: 'trace', place: 'Results' }))['sources']
    await expect.poll(trace, { timeout: 10_000 }).toEqual(holding({ id: source, state: 'changed', value: '48.2' }))
    await acme.boss.edit(id, [{ edit: 'updateLinks', links: 'all' }])
    expect(await texts(acme.boss, id, { place: 'paragraph 2' })).toEqual(['Revenue grew 51 this year.'])
    expect(await trace()).toEqual(holding({ id: source, state: 'current' }))
  })
  it('L01 checks every number of a paragraph and every series of a chart, not only one of them', async () => {
    await judgeDocumentLinks(acme)
  })
  it('P04 asks about every number from a closed file in one paragraph, not only about one of them', async () => {
    await joins(office, acme, 'reader', 'viewer')
    const { boss } = acme,
      id = await report(acme, boss, 'Asked about twice'),
      home = good(await office.settings.addWorkspace(boss.key, 'Closed to others', 'UTC')).id
    const made = async (title: string): Promise<string> => {
      const source = idIn(await boss.do('create', { type: 'spreadsheet', title, in: home }))
      await boss.edit(source, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[title.length]] }])
      return source
    }
    const run = async (title: string): Promise<unknown> => ({
        linked: { artifact: await made(title), address: 'Sheet1!A1' },
      }),
      asked = await send(boss, id, await boss.read(id), [
        {
          edit: 'insertBlocks',
          where: 'start',
          blocks: [{ paragraph: [await run('Secret A'), { text: ' and ' }, await run('Secret Bee')] }],
        },
      ])
    expect(asked).toMatchObject({ status: 'waiting_for_approval' })
    const page = JSON.stringify(
      await office.settings.approval(boss.key, idIn(good(asked), 'approvalUrl').split('/').at(-1) ?? ''),
    )
    expect([page.includes('Secret A'), page.includes('Secret Bee')]).toEqual([true, true])
  })
  it('H03 updates a chart and a number from one spreadsheet in the same call, and the link of the chart says so', async () => {
    const source = idIn(await acme.boss.do('create', { type: 'spreadsheet', title: 'Drivers', in: acme.shared })),
      id = await report(acme, acme.boss, 'Charted')
    await acme.boss.edit(source, [
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['', 'Cloud'],
          ['2024', 310],
          ['2025', 320],
        ],
      },
    ])
    const agent = await agentOf(acme.boss),
      from = { artifact: source, address: 'Sheet1!B3' }
    good(
      await send(agent, id, await agent.read(id), [
        {
          edit: 'addChart',
          where: 'end',
          kind: 'column',
          name: 'Growth',
          data: { artifact: source, range: 'Sheet1!A1:B3' },
        },
        { edit: 'linkTo', at: 'paragraph 2', part: { find: '12%' }, ...from },
      ]),
    )
    await agent.edit(source, [{ edit: 'setCells', at: 'Sheet1!B3', values: [[777]] }])
    const trace = async (): Promise<string> =>
      JSON.stringify((await agent.do('fetch', { id, what: 'trace' }))['sources'])
    await expect.poll(trace, { timeout: 10_000 }).toContain('"changed"')
    await agent.edit(id, [{ edit: 'updateLinks', links: 'all' }])
    expect(await trace()).not.toContain('"changed"')
    expect(await trace()).toMatch(/Sheet1!A1:B3 in/)
    judgeUpdatedLinks(await agent.read(id))
  })
  it('L06 lists the numbers that have no source, and not the years', async () => {
    const id = await report(acme, acme.boss, 'Open')
    expect((await acme.boss.do('fetch', { id, what: 'trace' }))['sources']).toEqual([
      expect.objectContaining({ place: 'paragraph 2', value: '12%' }),
      expect.objectContaining({ place: 'table 1 B2', value: '48.2' }),
    ])
    await acme.boss.edit(id, [{ edit: 'citeSource', at: 'paragraph 2 "12%"', web: 'https://example.com/report' }])
    expect((await acme.boss.do('fetch', { id, what: 'trace' }))['sources']).toEqual([
      expect.objectContaining({
        place: 'paragraph 2 "12%"',
        value: '12%',
        state: 'cited',
        from: saying('https://example.com/report'),
      }),
      expect.objectContaining({
        place: 'table 1 B2',
        value: '48.2',
        state: 'no_source',
        from: saying('without a source'),
      }),
    ])
  })
  it('P05 keeps hidden text, deleted words and comments from a viewer, in readings, searches and downloads', async () => {
    const id = await opened(
        'Shown',
        `<w:p>${run('Open words.')}${run(' secretplan', '<w:rPr><w:vanish/></w:rPr>')}</w:p>${trackedBody}`,
      ),
      vic = await joins(office, acme, 'vic', 'viewer'),
      com = await joins(office, acme, 'com', 'commenter')
    await com.edit(id, [{ edit: 'addComment', at: 'paragraph 1', text: 'Why so short?' }])
    expect((await com.do('fetch', { id, what: 'comments' }))['comments']).toEqual(
      holding({ text: 'Why so short?', by: 'com', place: 'paragraph 1' }),
    )
    expect((await texts(acme.boss, id))[0]).toBe('Open words. secretplan')
    expect((await texts(vic, id))[0]).toBe('Open words.')
    const agent = await agentOf(vic, true),
      seen = JSON.stringify([await agent.read(id), await com.read(id), await com.do('fetch', { id, what: 'outline' })])
    expect([seen.includes('secretplan'), seen.includes('10%'), seen.includes('Tracked')]).toEqual([false, false, false])
    expect((await vic.do('search', { query: 'secretplan' }))['results']).toEqual([])
    expect((await acme.boss.do('search', { query: 'secretplan' }))['results']).toEqual(holding({ id }))
    const clean = readDocument(await bytesAt(await vic.do('download', { id, format: 'office' })), 'x').doc
    expect([clean.margin.comments.length, clean.inline(clean.blocks[0]?.element ?? clean.body.container).text]).toEqual(
      [0, 'Open words.'],
    )
    expect(await com.tryEdit(id, [{ edit: 'setText', at: 'paragraph 1', text: 'x' }])).toMatchObject({
      refused: 'not_allowed',
    })
  })
  it('P05 traces a linked number that is hidden for editors only', async () => {
    const source = idIn(await acme.boss.do('create', { type: 'spreadsheet', title: 'Openbook', in: acme.shared })),
      gone = '<w:rPr><w:vanish/></w:rPr>'
    await acme.boss.edit(source, [
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Seen', 77],
          ['Unseen', 88],
        ],
      },
    ])
    const id = await opened('Traced', `<w:p>${run('Seen is ')}</w:p><w:p>${run('Unseen is ', gone)}</w:p>`),
      reader = await joins(office, acme, 'rea', 'viewer')
    good(
      await send(acme.boss, id, await acme.boss.read(id), [
        { edit: 'linkTo', at: 'paragraph 1', part: { from: 8, to: 8 }, artifact: source, address: 'Sheet1!B1' },
        { edit: 'linkTo', at: 'paragraph 2', part: { from: 10, to: 10 }, artifact: source, address: 'Sheet1!B2' },
      ]),
    )
    const trace = async (who: Caller): Promise<readonly boolean[]> => {
      const said = tracePayload(await who.do('fetch', { id, what: 'trace' }))
      return [said.includes('Sheet1!B1'), said.includes('Sheet1!B2'), said.includes('88')]
    }
    expect(await trace(acme.boss)).toEqual([true, true, true])
    expect(await trace(reader)).toEqual([true, false, false])
  })
  it('T10 finds words in a document, and names the place', async () => {
    const id = await report(acme, acme.boss, 'Searched')
    await acme.boss.edit(id, [{ edit: 'setText', at: 'Outlook, paragraph 1', text: 'Wintergreen forecast' }])
    expect((await acme.boss.do('search', { query: 'Wintergreen' }))['results']).toEqual(
      holding({ id, place: 'paragraph 4' }),
    )
  })
  it('E07 compares two versions as words added and removed', async () => {
    const id = await report(acme, acme.boss, 'Compared'),
      before = numberIn(await acme.boss.read(id))
    await acme.boss.edit(id, [
      { edit: 'replaceText', find: '12%', replacement: 'almost 14%' },
      { edit: 'deleteBlocks', blocks: ['Outlook, paragraph 1'] },
    ])
    expect((await acme.boss.do('fetch', { id, what: 'comparison', since: before }))['differences']).toEqual([
      { place: 'paragraph 4', textBefore: 'Nothing changes.' },
      {
        place: 'paragraph 2',
        textBefore: 'Revenue grew 12% this year.',
        textAfter: 'Revenue grew almost 14% this year.',
      },
    ])
  })
})
const holdingText = (part: string): unknown => expect.arrayContaining([saying(part)])
