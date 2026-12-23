import { expect } from 'vitest'
import { readFile } from 'node:fs/promises'
import { isRefusal } from '@office/core'
import { pages, readDeck, shapesOn } from '@office/deck'
import { loadFonts } from '@office/draw'
import { unpackFiles } from '@office/ooxml'
import type { Office } from '@office/server'
import { agentOf, holding, idIn, joins, saying, type Caller, type Company } from './test-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { texts, bytesAt } from './reading-artifacts.ts'
const fontFolder = new URL('../../../draw/fonts/', import.meta.url)
export async function judgeMekko(id: string, acme: Company, origin: string): Promise<void> {
  const auth = await agentOf(acme.boss)
  const http = overHttp(auth, origin).caller,
    mcp = overMcp(auth, origin)
  const input = {
    edit: 'addMekko',
    slide: 'Slide 1',
    name: 'Regions',
    position: { x: 40, y: 110, width: 880, height: 350 },
    mode: 'percent',
    series: ['Base', 'New'],
    columns: [
      { label: 'East', values: [30, 10] },
      { label: 'West', values: [10, 50] },
    ],
  }
  const made = await mcp.edit(id, [input])
  const text = await texts(http, id, { place: 'Slide 1' })
  expect(text).toEqual(expect.arrayContaining(['East · 40%', 'West · 60%', '75%']))
  const deck = readDeck(await bytesAt(await http.do('download', { id, format: 'office' })), 'sales').deck
  const shapes = shapesOn(deck.tree(deck.slides[0]?.path ?? ''))
  expect(shapes.find((s) => s.name === 'Regions')?.element.name).toBe('p:grpSp')
  expect(shapes.filter((s) => s.name.startsWith('Regions / segment '))).toHaveLength(4)
  await http.do('undo', { of: [idIn(made, 'change')] })
  expect(await texts(mcp, id, { place: 'Slide 1' })).toEqual(['Revenue grew 12%'])
  await http.edit(id, [
    {
      ...input,
      mode: 'units',
      horizontal: true,
      series: ['Price'],
      columns: [
        { label: 'A', width: 2, values: [5] },
        { label: 'B', width: 3, values: [10] },
      ],
    },
  ])
  expect(await texts(mcp, id, { place: 'Slide 1' })).toContain('Weighted mean · 8')
}
export async function judgePrintMasters(id: string, acme: Company, office: Office, origin: string): Promise<void> {
  const auth = await agentOf(acme.boss)
  const http = overHttp(auth, origin).caller,
    mcp = overMcp(auth, origin)
  await http.edit(id, [{ edit: 'setPrintMaster', kind: 'notes', header: 'Presenter only', footer: 'Rehearsal' }])
  const handouts = await mcp.edit(id, [{ edit: 'setPrintMaster', kind: 'handout', header: 'Team reading', slots: 2 }])
  const master = async (place: string) => (await mcp.do('fetch', { id, what: 'object', place }))['objects']
  expect(await master('Notes Master')).toEqual(holding({ text: saying('Presenter only') }))
  expect(await master('Handout Master')).toEqual(holding({ text: saying('Team reading') }))
  await http.edit(id, [{ edit: 'setNotes', slide: 'Slide 1', text: 'Remember this' }])
  const guest = await joins(office, acme, 'handoutguest', 'viewer')
  expect(await guest.send('fetch', { id, what: 'object', place: 'Notes Master' })).toHaveProperty(
    'refused',
    'not_allowed',
  )
  const clean = readDeck(await bytesAt(await guest.do('download', { id, format: 'office' })), 'clean').deck
  expect(clean.related(clean.main, 'notesMaster')).toBeUndefined()
  const deck = readDeck(await bytesAt(await http.do('download', { id, format: 'office' })), 'paper').deck
  const notes = deck.related(deck.main, 'notesMaster'),
    handout = deck.related(deck.main, 'handoutMaster')
  expect(deck.related(deck.related(deck.slides[0]?.path ?? '', 'notesSlide') ?? '', 'notesMaster')).toBe(notes)
  expect(JSON.stringify(deck.tree(notes ?? ''))).toContain('Rehearsal')
  expect(JSON.stringify(deck.tree(handout ?? ''))).toContain('Team reading')
  const fonts = await loadFonts((file) => readFile(new URL(file, fontFolder)))
  for (const layout of ['notes', 'handouts'] as const) {
    const output = pages(deck, undefined, fonts, { layout })
    if (isRefusal(output)) throw new Error(output.message)
    expect(output.count).toBe(layout === 'notes' ? 2 : 1)
    for (let i = 0; i < output.count; i++) {
      const text = output
        .page(i)
        ?.instructions.flatMap((item) => (item.kind === 'glyphs' ? [item.text] : []))
        .join('')
      expect(text).toContain(layout === 'notes' ? 'Presenter only' : 'Team reading')
      expect(text?.includes('Remember this')).toBe(layout === 'notes' && i === 0)
      expect(text?.includes('Rehearsal')).toBe(layout === 'notes')
    }
  }
  await mcp.do('undo', { of: [idIn(handouts, 'change')] })
  expect(await master('Handout Master')).not.toEqual(holding({ text: saying('Team reading') }))
  expect(await master('Notes Master')).toEqual(holding({ text: saying('Presenter only') }))
}
export async function judgeHandouts(id: string, acme: Company, office: Office, origin: string): Promise<void> {
  const auth = await agentOf(acme.boss)
  const http = overHttp(auth, origin).caller,
    mcp = overMcp(auth, origin)
  await acme.boss.edit(id, [
    { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Last' },
    { edit: 'setSlide', slide: 'Slide 2', hidden: true },
    { edit: 'setNotes', slide: 'Slide 1', text: 'Private notes' },
  ])
  const pdf = { id, format: 'pdf' }
  const count = async (who: Caller, slides: object) =>
    new TextDecoder().decode(await bytesAt(await who.do('download', { ...pdf, slides }))).match(/\/Type\s*\/Page\b/g)
      ?.length
  expect(await count(http, { layout: 'slides' })).toBe(2)
  expect(await count(mcp, { layout: 'handouts2' })).toBe(1)
  expect(await count(http, { layout: 'handouts2', includeHidden: true })).toBe(2)
  expect(await count(mcp, { layout: 'handouts9', includeHidden: true })).toBe(1)
  expect(await count(http, { layout: 'handouts3' })).toBe(1)
  expect(await count(mcp, { layout: 'notes', numbers: [3, 1] })).toBe(2)
  const spectator = await joins(office, acme, 'audience', 'viewer')
  expect(
    await overMcp(await agentOf(spectator), origin).send('download', { ...pdf, slides: { layout: 'notes' } }),
  ).toHaveProperty('refused', 'not_allowed')
  for (const slides of [{ numbers: [2] }, { numbers: [4] }, { numbers: [1, 1] }]) {
    expect(await http.send('download', { ...pdf, slides })).toHaveProperty('refused', 'invalid')
  }
}
export async function judgeSlideImages(id: string, acme: Company, origin: string): Promise<void> {
  const mcp = overMcp(await agentOf(acme.boss), origin)
  const request = { id, format: 'png', width: 480 }
  const slides = { numbers: [2, 1], background: '#174664' }
  const files = unpackFiles(await bytesAt(await mcp.do('download', { ...request, slides })))
  expect([...files.keys()]).toEqual(['slide-2.png', 'slide-1.png'])
  for (const bytes of files.values()) expect(Array.from(bytes.subarray(16, 24))).toEqual([0, 0, 1, 224, 0, 0, 1, 14])
  for (const change of [
    { place: 'Slide 1', slides },
    { format: 'office', slides },
    { slides: { layout: 'handouts4' } },
  ]) {
    expect(await mcp.send('download', { ...request, ...change })).toHaveProperty('refused', 'invalid')
  }
}
export async function judgePreview(id: string, acme: Company): Promise<void> {
  expect((await bytesAt(await acme.boss.do('download', { id, format: 'png', place: 'Slide 1' }))).slice(1, 4)).toEqual(
    new TextEncoder().encode('PNG'),
  )
  expect((await bytesAt(await acme.boss.do('download', { id, format: 'pdf' }))).slice(0, 4)).toEqual(
    new TextEncoder().encode('%PDF'),
  )
  expect(
    idIn(await acme.boss.do('fetch', { id, what: 'picture', place: 'Slide 2' }), 'picture').length,
  ).toBeGreaterThan(1_000)
}

export async function judgeSavedChart(agent: Caller, id: string): Promise<void> {
  const files = unpackFiles(await bytesAt(await agent.do('download', { id, format: 'office' })))
  const charts = [...files].filter(([path]) => path.startsWith('ppt/charts/') && path.endsWith('.xml'))
  expect(charts).toHaveLength(1)
  const series = new TextDecoder().decode(charts[0]?.[1])
  expect(series).toContain('<c:v>777</c:v>')
  expect(series).not.toContain('<c:v>320</c:v>')
}
