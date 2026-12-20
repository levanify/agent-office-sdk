import { unpackFiles } from '@office/ooxml'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { pages, readDeck, shapesOn, writeDeck, emptyDeck, notesOf } from '@office/deck'
import { loadFonts } from '@office/draw'
import { decks, picturePainter, spreadsheets, type Office, type Reply } from '@office/server'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { z } from 'zod'
import { agentOf, company, emailOf, good, holding, idIn, joins, listIn, makePlace, numberIn, openOffice, saying, type Caller, type Company, type Place } from './test-office.ts'

const fontFolder = new URL('../../../draw/fonts/', import.meta.url), Text = z.looseObject({ place: z.string(), text: z.string(), kind: z.string() })
describe('a deck on the real server', () => {
  let place: Place, office: Office, acme: Company, origin: string
  beforeAll(async () => {
    place = await makePlace()
    const fonts = await loadFonts((file) => readFile(new URL(file, fontFolder))), first = openOffice(place), { port } = await first.listen({ port: 0 })
    await first.close()
    office = openOffice(place, { types: [decks(fonts), spreadsheets(fonts)], painter: await picturePainter(fontFolder), origin: `http://127.0.0.1:${port}` })
    await office.listen({ port })
    origin = 'http://127.0.0.1:' + port
    acme = await company(office, 'acme')
  }, 60_000)
  afterAll(async () => { await office.close(); await place.drop() })

  const pitch = async (who: Caller, title: string): Promise<string> => {
    const id = idIn(await who.do('create', { type: 'deck', title, in: acme.shared }))
    await who.edit(id, [{ edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Revenue grew 12%' }, { edit: 'addSlide', layout: 'Title and Content', where: 'end', title: 'What comes next' }])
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
  const send = (who: Caller, id: string, look: Reply, edits: readonly object[]): Promise<Reply | Refusal> =>
    who.send('edit', { id, changeId: who.changeId(), request: idIn(look, 'request'), seen: [idIn(look, 'seen')], reliedOn: [idIn(look, 'seen')], baseRevision: numberIn(look), edits })

  it('D01 makes a deck, edits it and reads the slides back', async () => {
    const id = await pitch(acme.boss, 'Pitch'), outline = await acme.boss.do('fetch', { id, what: 'outline' })
    expect(outline['outline']).toEqual(holding({ place: 'Slide 1', title: saying('Revenue grew 12%') }))
    const done = await acme.boss.edit(id, [{ edit: 'setText', at: 'Slide 1/Title 1', text: 'Revenue grew 14%' }])
    expect(done['changes']).toEqual(holding({ place: 'Slide 1/Title 1', text: 'Revenue grew 14%' }))
    expect(await texts(acme.boss, id, { place: 'Slide 1' })).toEqual(['Revenue grew 14%'])
  })
  it('E08 undoes a deleted slide, and keeps what others did after it', async () => {
    const id = await pitch(acme.boss, 'Undone'), first = await acme.boss.edit(id, [{ edit: 'deleteSlides', slides: ['Slide 1'] }])
    await acme.boss.edit(id, [{ edit: 'setText', at: 'Slide 1/Title 1', text: 'Kept' }])
    const look = await acme.boss.read(id)
    expect(await acme.boss.send('undo', { of: [idIn(first, 'change')], changeId: acme.boss.changeId(), request: idIn(look, 'request'), seen: [idIn(look, 'seen')] })).toMatchObject({ status: 'done' })
    expect((await texts(acme.boss, id)).filter((t) => t !== '')).toEqual(['Revenue grew 12%', 'Kept'])
  })
  it('E03 joins changes to two shapes from one base, and refuses two texts for one shape', async () => {
    const id = await pitch(acme.boss, 'Both'), ben = await joins(office, acme, 'ben', 'editor'), mine = await acme.boss.read(id), his = await ben.read(id, { place: 'Slide 2/Title 1' }), also = await ben.read(id, { place: 'Slide 1/Title 1' })
    expect(await send(acme.boss, id, mine, [{ edit: 'setText', at: 'Slide 1/Title 1', text: 'Mine' }])).toMatchObject({ status: 'done' })
    expect(await send(ben, id, his, [{ edit: 'setText', at: 'Slide 2/Title 1', text: 'His' }])).toMatchObject({ status: 'done' })
    expect(await send(ben, id, also, [{ edit: 'setText', at: 'Slide 1/Title 1', text: 'Other' }])).toMatchObject({ refused: 'changed_since' })
    expect((await texts(ben, id)).filter((t) => t !== '')).toEqual(['Mine', 'His'])
  })
  it('F03 takes a pptx file, edits it and gives it back with everything else as it was', async () => {
    const before = writeDeck(emptyDeck('Made elsewhere')).bytes, id = idIn(await acme.boss.do('create', { type: 'deck', title: 'Arrived', from: await arrive('Arrived.pptx', before), in: acme.shared }))
    await acme.boss.edit(id, [{ edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Added here' }, { edit: 'setNotes', slide: 'Slide 1', text: 'Say this' }])
    const full = readDeck(await bytesAt(await acme.boss.do('download', { id, format: 'office' })), 'x').deck, [slide] = full.slides
    expect(slide === undefined ? [] : [shapesOn(full.tree(slide.path)).map((s) => s.name), notesOf(full, slide.path)]).toEqual([['Title 1'], 'Say this'])
  })
  it('F04 refuses a damaged PowerPoint file with words that a person understands', async () => {
    expect(await acme.boss.send('create', { type: 'deck', title: 'Broken', from: await arrive('Broken.pptx', new TextEncoder().encode('not a deck')), in: acme.shared, changeId: acme.boss.changeId() })).toMatchObject({ refused: 'invalid' })
  })
  it('R01 exports slide images of a chosen width through HTTP and MCP', async () => {
    const id = await pitch(acme.boss, 'Still'), auth = await agentOf(acme.boss)
    const mcp = overMcp(auth, origin), http = overHttp(auth, origin).caller
    const request = { id, place: 'Slide 2', format: 'jpeg', width: 960 }
    const reply = await http.do('download', request)
    const response = await fetch(idIn(reply, 'url'))
    expect(response.headers.get('content-type')).toContain('image/jpeg')
    expect([...new Uint8Array(await response.arrayBuffer()).slice(0, 3)]).toEqual([255, 216, 255])
    const png = await bytesAt(await mcp.do('download', { ...request, format: 'png', width: 1920 }))
    expect(new DataView(png.buffer, png.byteOffset).getUint32(16)).toBe(1920)
    for (const change of [{ width: -1 }, { width: 20000 }, { format: 'pdf' }]) {
      expect(await mcp.send('download', { ...request, ...change })).toHaveProperty('refused', 'invalid')
    }
  })
  it('H14 keeps interpolation on a linked percentage chart through refresh, export and undo', async () => {
    const source = idIn(await acme.boss.do('create', { type: 'spreadsheet', title: 'Area source', in: acme.shared })), id = await pitch(acme.boss, 'Areas')
    const auth = await agentOf(acme.boss), http = overHttp(auth, origin).caller, mcp = overMcp(auth, origin)
    await http.edit(source, [{ edit: 'setCells', at: 'Sheet1!A1', values: [['Period', 'North', 'South'], ['A', 10, 5], ['B', null, 10], ['C', 30, 20]] }])
    await http.edit(id, [{ edit: 'addChart', on: 'Slide 2', kind: 'percent_area', name: 'Mix', data: { artifact: source, range: 'Sheet1!A1:C4' } }])
    const chart = 'Slide 2/Mix', read = async () => JSON.stringify(await mcp.do('fetch', { id, what: 'content', place: chart }))
    const style = await mcp.edit(id, [{ edit: 'setChartStyle', chart, areaBlanks: 'interpolate' }])
    expect(await read()).toContain('interpolated')
    await http.do('undo', { of: [idIn(style, 'change')] })
    expect(await read()).not.toContain('interpolated')
    await http.edit(id, [{ edit: 'setChartStyle', chart, areaBlanks: 'interpolate' }])
    await http.edit(source, [{ edit: 'setCells', at: 'Sheet1!B4', values: [[42]] }])
    await mcp.edit(id, [{ edit: 'updateLinks', links: 'all' }])
    expect(await read()).toContain('interpolated')
    expect(await read()).toContain('42')
    const files = unpackFiles(await bytesAt(await mcp.do('download', { id, format: 'office' })))
    const chartXml = [...files].find(([path]) => path.startsWith('ppt/charts/') && path.endsWith('.xml'))?.[1]
    expect(new TextDecoder().decode(chartXml)).toContain('ao:areaBlanks')
    expect(await http.do('download', { id, format: 'pdf' })).toHaveProperty('status', 'ready')
  })
  it('D04 exports a proportional Mekko as grouped, individually editable native shapes', async () => {
    const id = await pitch(acme.boss, 'Sales mix'), auth = await agentOf(acme.boss)
    const http = overHttp(auth, origin).caller, mcp = overMcp(auth, origin)
    const input = { edit: 'addMekko', slide: 'Slide 1', name: 'Regions', position: { x: 40, y: 110, width: 880, height: 350 }, mode: 'percent',
      series: ['Base', 'New'], columns: [{ label: 'East', values: [30, 10] }, { label: 'West', values: [10, 50] }] }
    const made = await mcp.edit(id, [input])
    const text = await texts(http, id, { place: 'Slide 1' })
    expect(text).toEqual(expect.arrayContaining(['East · 40%', 'West · 60%', '75%']))
    const deck = readDeck(await bytesAt(await http.do('download', { id, format: 'office' })), 'sales').deck
    const shapes = shapesOn(deck.tree(deck.slides[0]?.path ?? ''))
    expect(shapes.find((s) => s.name === 'Regions')?.element.name).toBe('p:grpSp')
    expect(shapes.filter((s) => s.name.startsWith('Regions / segment '))).toHaveLength(4)
    await http.do('undo', { of: [idIn(made, 'change')] })
    expect(await texts(mcp, id, { place: 'Slide 1' })).toEqual(['Revenue grew 12%'])
    await http.edit(id, [{ ...input, mode: 'units', horizontal: true, series: ['Price'], columns: [{ label: 'A', width: 2, values: [5] }, { label: 'B', width: 3, values: [10] }] }])
    expect(await texts(mcp, id, { place: 'Slide 1' })).toContain('Weighted mean · 8')
  })
  it('R01 edits and reads independent print masters, saves them to PowerPoint and undoes one', async () => {
    const id = await pitch(acme.boss, 'Paper'), auth = await agentOf(acme.boss)
    const http = overHttp(auth, origin).caller, mcp = overMcp(auth, origin)
    await http.edit(id, [{ edit: 'setPrintMaster', kind: 'notes', header: 'Presenter only', footer: 'Rehearsal' }])
    const handouts = await mcp.edit(id, [{ edit: 'setPrintMaster', kind: 'handout', header: 'Team reading', slots: 2 }])
    const master = async (place: string) => (await mcp.do('fetch', { id, what: 'object', place }))['objects']
    expect(await master('Notes Master')).toEqual(holding({ text: saying('Presenter only') }))
    expect(await master('Handout Master')).toEqual(holding({ text: saying('Team reading') }))
    await http.edit(id, [{ edit: 'setNotes', slide: 'Slide 1', text: 'Remember this' }])
    const guest = await joins(office, acme, 'handoutguest', 'viewer')
    expect(await guest.send('fetch', { id, what: 'object', place: 'Notes Master' })).toHaveProperty('refused', 'not_allowed')
    const clean = readDeck(await bytesAt(await guest.do('download', { id, format: 'office' })), 'clean').deck
    expect(clean.related(clean.main, 'notesMaster')).toBeUndefined()
    const deck = readDeck(await bytesAt(await http.do('download', { id, format: 'office' })), 'paper').deck
    const notes = deck.related(deck.main, 'notesMaster'), handout = deck.related(deck.main, 'handoutMaster')
    expect(deck.related(deck.related(deck.slides[0]?.path ?? '', 'notesSlide') ?? '', 'notesMaster')).toBe(notes)
    expect(JSON.stringify(deck.tree(notes ?? ''))).toContain('Rehearsal')
    expect(JSON.stringify(deck.tree(handout ?? ''))).toContain('Team reading')
    const fonts = await loadFonts((file) => readFile(new URL(file, fontFolder)))
    for (const layout of ['notes', 'handouts'] as const) {
      const output = pages(deck, undefined, fonts, { layout })
      if (isRefusal(output)) throw new Error(output.message)
      expect(output.count).toBe(layout === 'notes' ? 2 : 1)
      for (let i = 0; i < output.count; i++) {
        const text = output.page(i)?.instructions.flatMap((item) => item.kind === 'glyphs' ? [item.text] : []).join('')
        expect(text).toContain(layout === 'notes' ? 'Presenter only' : 'Team reading')
        expect(text?.includes('Remember this')).toBe(layout === 'notes' && i === 0)
        expect(text?.includes('Rehearsal')).toBe(layout === 'notes')
      }
    }
    await mcp.do('undo', { of: [idIn(handouts, 'change')] })
    expect(await master('Handout Master')).not.toEqual(holding({ text: saying('Team reading') }))
    expect(await master('Notes Master')).toEqual(holding({ text: saying('Presenter only') }))
  })
  it('R01 prints visible slides, compact handouts and private speaker pages over HTTP and MCP', async () => {
    const id = await pitch(acme.boss, 'Print'), auth = await agentOf(acme.boss)
    const http = overHttp(auth, origin).caller, mcp = overMcp(auth, origin)
    await acme.boss.edit(id, [{ edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Last' }, { edit: 'setSlide', slide: 'Slide 2', hidden: true }, { edit: 'setNotes', slide: 'Slide 1', text: 'Private notes' }])
    const pdf = { id, format: 'pdf' }
    const count = async (who: Caller, slides: object) => new TextDecoder().decode(await bytesAt(await who.do('download', { ...pdf, slides }))).match(/\/Type\s*\/Page\b/g)?.length
    expect(await count(http, { layout: 'slides' })).toBe(2)
    expect(await count(mcp, { layout: 'handouts2' })).toBe(1)
    expect(await count(http, { layout: 'handouts2', includeHidden: true })).toBe(2)
    expect(await count(mcp, { layout: 'notes', numbers: [3, 1] })).toBe(2)
    const spectator = await joins(office, acme, 'audience', 'viewer')
    expect(await overMcp(await agentOf(spectator), origin).send('download', { ...pdf, slides: { layout: 'notes' } })).toHaveProperty('refused', 'not_allowed')
    for (const slides of [{ numbers: [2] }, { numbers: [4] }, { numbers: [1, 1] }]) {
      expect(await http.send('download', { ...pdf, slides })).toHaveProperty('refused', 'invalid')
    }
  })
  it('R01 downloads a batch in slide order with a chosen background and size', async () => {
    const id = await pitch(acme.boss, 'Images'), mcp = overMcp(await agentOf(acme.boss), origin)
    const request = { id, format: 'png', width: 480 }
    const slides = { numbers: [2, 1], background: '#174664' }
    const files = unpackFiles(await bytesAt(await mcp.do('download', { ...request, slides })))
    expect([...files.keys()]).toEqual(['slide-2.png', 'slide-1.png'])
    for (const bytes of files.values()) expect(Array.from(bytes.subarray(16, 24))).toEqual([0, 0, 1, 224, 0, 0, 1, 14])
    for (const change of [{ place: 'Slide 1', slides }, { format: 'office', slides }, { slides: { layout: 'handouts4' } }]) {
      expect(await mcp.send('download', { ...request, ...change })).toHaveProperty('refused', 'invalid')
    }
  })
  it('R01 gives a picture of a slide and the whole deck as a pdf', async () => {
    const id = await pitch(acme.boss, 'Seen')
    expect((await bytesAt(await acme.boss.do('download', { id, format: 'png', place: 'Slide 1' }))).slice(1, 4)).toEqual(new TextEncoder().encode('PNG'))
    expect((await bytesAt(await acme.boss.do('download', { id, format: 'pdf' }))).slice(0, 4)).toEqual(new TextEncoder().encode('%PDF'))
    expect(idIn(await acme.boss.do('fetch', { id, what: 'picture', place: 'Slide 2' }), 'picture').length).toBeGreaterThan(1_000)
  })
  it('L01 shows a number of a spreadsheet on a slide, says when it changed, and takes the new one', async () => {
    const source = idIn(await acme.boss.do('create', { type: 'spreadsheet', title: 'Model', in: acme.shared })), id = await pitch(acme.boss, 'Linked')
    await acme.boss.edit(source, [{ edit: 'setCells', at: 'Sheet1!A1', values: [['Revenue', 48.2]] }])
    good(await send(acme.boss, id, await acme.boss.read(id), [{ edit: 'linkTo', at: 'Slide 1/Title 1', part: { find: '12%' }, artifact: source, address: 'Sheet1!B1' }]))
    expect(await texts(acme.boss, id, { place: 'Slide 1/Title 1' })).toEqual(['Revenue grew 48.2'])
    await acme.boss.edit(source, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[51]] }])
    const trace = async (): Promise<unknown> => (await acme.boss.do('fetch', { id, what: 'trace', place: 'Slide 1' }))['sources']
    await expect.poll(trace, { timeout: 10_000 }).toEqual(holding({ id: source, state: 'changed', value: '48.2' }))
    await acme.boss.edit(id, [{ edit: 'updateLinks', links: 'all' }])
    expect(await texts(acme.boss, id, { place: 'Slide 1/Title 1' })).toEqual(['Revenue grew 51'])
    expect(await trace()).toEqual(holding({ id: source, state: 'current' }))
  })
  it('H03 updates a chart and a number from one spreadsheet in the same call, and the link of the chart says so', async () => {
    const source = idIn(await acme.boss.do('create', { type: 'spreadsheet', title: 'Drivers', in: acme.shared })), id = await pitch(acme.boss, 'Charted')
    await acme.boss.edit(source, [{ edit: 'setCells', at: 'Sheet1!A1', values: [['', 'Cloud'], ['2024', 310], ['2025', 320]] }])
    const agent = await agentOf(acme.boss), from = { artifact: source, address: 'Sheet1!B3' }
    good(await send(agent, id, await agent.read(id), [{ edit: 'addChart', on: 'Slide 2', kind: 'column', name: 'Growth', data: { artifact: source, range: 'Sheet1!A1:B3' } }, { edit: 'linkTo', at: 'Slide 1/Title 1', part: { find: '12%' }, ...from }]))
    await agent.edit(source, [{ edit: 'setCells', at: 'Sheet1!B3', values: [[777]] }])
    const trace = async (): Promise<string> => JSON.stringify((await agent.do('fetch', { id, what: 'trace' }))['sources'])
    await expect.poll(trace, { timeout: 10_000 }).toContain('"changed"')
    await agent.edit(id, [{ edit: 'updateLinks', links: 'all' }])
    expect(await trace()).not.toContain('"changed"')
    expect(await trace()).toMatch(/Sheet1!A1:B3 in/)
    const said = JSON.stringify(await agent.do('fetch', { id, what: 'content' }))
    expect(said.match(/777/g)?.length).toBeGreaterThanOrEqual(2)
    expect(said).not.toContain('320')
  })
  it('P05 keeps speaker notes and comments from a viewer, in readings, searches and downloads', async () => {
    const id = await pitch(acme.boss, 'Shown'), vic = await joins(office, acme, 'vic', 'viewer'), com = await joins(office, acme, 'com', 'commenter')
    await acme.boss.edit(id, [{ edit: 'setNotes', slide: 'Slide 1', text: 'secret plan' }])
    await com.edit(id, [{ edit: 'addComment', at: 'Slide 1/Title 1', text: 'Why hidden?' }])
    expect((await com.do('fetch', { id, what: 'comments' }))['comments']).toEqual(holding({ text: 'Why hidden?', by: 'com', place: 'Slide 1/Title 1' }))
    expect(await texts(acme.boss, id, { place: 'Slide 1' })).toEqual(['Revenue grew 12%', 'secret plan'])
    const agent = await agentOf(vic, true)
    expect(JSON.stringify([await agent.read(id), await com.read(id)])).not.toContain('secret')
    expect((await vic.do('search', { query: 'secret' }))['results']).toEqual([])
    expect(await com.tryEdit(id, [{ edit: 'setText', at: 'Slide 1/Title 1', text: 'x' }])).toMatchObject({ refused: 'not_allowed' })
  })
  it('T04 says in the reply that a text no longer fits', async () => {
    const id = await pitch(acme.boss, 'Too much'), done = await acme.boss.edit(id, [{ edit: 'setText', at: 'Slide 1/Title 1', text: 'Revenue grew in every region. '.repeat(170) }])
    expect(done['errors']).toEqual([{ place: 'Slide 1/Title 1', error: 'Text does not fit its height' }])
    expect((await acme.boss.edit(id, [{ edit: 'setText', at: 'Slide 1/Title 1', text: 'Short' }]))['errors']).toEqual([])
  })
  it('T10 finds words on a slide, and names the place', async () => {
    const id = await pitch(acme.boss, 'Searched')
    await acme.boss.edit(id, [{ edit: 'setText', at: 'Slide 2/Title 1', text: 'Wintergreen forecast' }])
    expect((await acme.boss.do('search', { query: 'Wintergreen' }))['results']).toEqual(holding({ id, place: 'Slide 2/Title 1' }))
  })
  it('P12 names the notes and the workbook that came from another deck before somebody else may edit them', async () => {
    const source = await pitch(acme.boss, 'With a chart')
    await joins(office, acme, 'cy')
    await acme.boss.edit(source, [{ edit: 'setNotes', slide: 'Slide 1', text: 'secret plan' }, { edit: 'addChart', on: 'Slide 1', kind: 'column', title: 'Growth', data: { labels: ['2024', '2025'], series: [{ name: 'Services', values: [100, 112] }] } }])
    const mine = idIn(await acme.boss.do('create', { type: 'deck', title: 'Mine' }))
    await acme.boss.edit(mine, [{ edit: 'duplicateSlide', slide: 'Slide 1', from: { artifact: source, revision: numberIn(await acme.boss.read(source)) } }])
    const waits = await acme.boss.do('share', { id: mine, change: { kind: 'give', to: emailOf(acme, 'cy'), role: 'editor' }, changeId: acme.boss.changeId() }), shown = JSON.stringify(await place.database.ask(`select shows from approval where id = '${idIn(waits, 'approvalUrl').split('/').at(-1) ?? ''}'`))
    expect(shown).toMatch(/The speaker note at Slide 1\/Notes.*The workbook at Slide 1\/Chart/)
  })
  it('P12 brings a slide from another deck that the person may open, with its notes where everybody may see them, and nothing from one they may not', async () => {
    const source = await pitch(acme.boss, 'Source of slides'), ed = await joins(office, acme, 'ed', 'editor'), to = idIn(await ed.do('create', { type: 'deck', title: 'Taking' })), closed = idIn(await acme.boss.do('create', { type: 'deck', title: 'Closed' }))
    await acme.boss.edit(source, [{ edit: 'setNotes', slide: 'Slide 1', text: 'secret plan' }])
    await acme.boss.edit(closed, [{ edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Closed words' }])
    const taken = numberIn(await ed.read(source))
    await ed.edit(to, [{ edit: 'duplicateSlide', slide: 'Slide 1', from: { artifact: source, revision: taken } }])
    expect(await texts(ed, to, { place: 'Slide 1' })).toEqual(['Revenue grew 12%', 'secret plan'])
    const ben = await joins(office, acme, 'bo'), shared = idIn(await ed.do('create', { type: 'deck', title: 'Both edit' })), ask = async (id: string, role: string): Promise<Reply | Refusal> => ed.send('share', { id, change: { kind: 'give', to: emailOf(acme, 'bo'), role }, changeId: ed.changeId() })
    good(await ed.approve(await ask(shared, 'editor')))
    const without = await ed.edit(shared, [{ edit: 'duplicateSlide', slide: 'Slide 1', from: { artifact: source, revision: taken } }])
    expect([await texts(ben, shared, { place: 'Slide 1' }), JSON.stringify(without)]).toEqual([['Revenue grew 12%'], saying('Copied without the speaker notes')])
    expect(await ask(to, 'editor')).toMatchObject({ refused: 'not_allowed', message: saying('speaker note at Slide 1/Notes') })
    expect(await ben.send('fetch', { id: to })).toMatchObject({ refused: 'not_found' })
    expect(await ed.approve(await ask(to, 'viewer'))).toMatchObject({ status: 'done' })
    expect(await texts(ben, to)).toEqual(['Revenue grew 12%'])
    const words = (from: string, revision: number): Promise<Reply | Refusal> => ed.tryEdit(to, [{ edit: 'duplicateSlide', slide: 'Slide 1', from: { artifact: from, revision } }])
    expect(await words(source, taken - 1)).toMatchObject({ refused: 'invalid' })
    expect(await words(closed, 2)).toMatchObject({ refused: 'invalid' })
    expect(JSON.stringify(await words(closed, 2))).not.toContain('Closed words')
  })
})
