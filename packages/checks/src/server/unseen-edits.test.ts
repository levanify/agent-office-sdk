import { pdfPlace } from './pdf-edits.ts'
import { placedPdf } from './placed-pdf.cases.ts'
import { OfficePackage } from '@office/ooxml'
import { given, sent } from './changed-in-office.ts'
import { isRefusal } from '@office/core'
import { pdfPages, type Reply } from '@office/server'
import { afterAll, beforeAll, expect, it } from 'vitest'
import { company, openOffice, agentOf, good, idIn, numberIn, saying, type Caller } from './test-office.ts'
import { agentsOffice, type AgentsOffice } from './working-agent.ts'

type Edit = Readonly<Record<string, unknown>>
let office: AgentsOffice, agent: Caller, owner: Caller
beforeAll(async () => {
  office = await agentsOffice()
  owner = office.acme.boss
  agent = await agentOf(owner)
}, 60000)
afterAll(async () => {
  await office.close()
})
const create = async (type: string, edits: readonly Edit[]) => {
  const id = idIn(await owner.do('create', { type, title: 'Quarter', in: office.acme.shared }))
  await owner.edit(id, edits)
  return id
}
const slide = { edit: 'addSlide', where: 'end', layout: 'Title Only', title: 'East and West' }
const table = 'Slide 1/Sales'
const deck = () =>
  create('deck', [
    slide,
    {
      edit: 'addTable',
      slide: 'Slide 1',
      name: 'Sales',
      position: { x: 60, y: 140, width: 400 },
      content: [
        ['Desk', 'Value'],
        ['East', '100'],
        ['West', '200'],
      ],
    },
  ])
const write = (cells: string, value: string) => ({ edit: 'setTableCells', table, cells, content: [[value]] })
const east = write('B2', '125'),
  west = write('B3', '270')
const trail = (look: Reply) => ({ request: idIn(look, 'request'), seen: [idIn(look, 'seen')] })
const send = (id: string, look: Reply, edit: Edit, changeId = agent.changeId()) =>
  agent.send('edit', { id, changeId, ...trail(look), baseRevision: numberIn(look), edits: [edit] })
const outcome = (r: Awaited<ReturnType<typeof send>>) => (isRefusal(r) ? r.refused : r['status'])
const saved = async (id: string) => (await owner.lines(id)).join('\n')
it('T03 refuses the second table replacement and accepts it after another look [cap:ACTION-EDIT]', async () => {
  const id = await deck(),
    read = await agent.read(id),
    key = agent.changeId()
  const first = good(await send(id, read, west, key))
  expect(idIn(good(await send(id, read, west, key)), 'change')).toBe(idIn(first, 'change'))
  const stale = await send(id, read, east)
  expect(outcome(stale)).toBe('changed_since')
  expect(stale).toMatchObject({ message: saying('same request') })
  expect(stale).toMatchObject({ message: saying('Read') })
  expect(await saved(id)).toContain('West | 270')
  const next = await agent.read(id, trail(first))
  good(await send(id, next, east))
  expect(await saved(id)).toContain('East | 125\nWest | 270')
})
it('T03 keeps a new row when a second edit uses the previous table [cap:ACTION-EDIT]', async () => {
  const id = await deck(),
    read = await agent.read(id)
  good(await send(id, read, { edit: 'insertTableRows', table, before: 2, content: [['North', '300']] }))
  expect(outcome(await send(id, read, east))).toBe('changed_since')
  expect(await saved(id)).toContain('North | 300')
})
it('T03 keeps the first replacement in a title when the second targets another word [cap:ACTION-EDIT]', async () => {
  const id = await deck(),
    read = await agent.read(id)
  const word = (find: string, text: string) => ({ edit: 'setText', at: 'Slide 1/Title 1', part: { find }, text })
  good(await send(id, read, word('East', 'North')))
  expect(outcome(await send(id, read, word('West', 'South')))).toBe('changed_since')
  expect(await saved(id)).toContain('North and West')
})
it('T03 commits one of two simultaneous replacements of a slide table [cap:ACTION-EDIT]', async () => {
  const id = await deck(),
    read = await agent.read(id)
  const both = await Promise.all([send(id, read, east), send(id, read, west)])
  expect(new Set(both.map(outcome))).toEqual(new Set(['changed_since', 'done']))
  expect(await saved(id)).toContain(isRefusal(both[0]) ? 'West | 270' : 'East | 125')
})
it('T03 merges independent chart title and gap edits from one reading [cap:ACTION-EDIT]', async () => {
  const id = await create('deck', [
    slide,
    {
      edit: 'addChart',
      on: 'Slide 1',
      kind: 'column',
      name: 'Values',
      data: { labels: ['Year'], series: [{ name: 'East', values: [20] }] },
    },
  ])
  const read = await agent.read(id),
    chart = 'Slide 1/Values'
  good(await send(id, read, { edit: 'setChartStyle', chart, gap: 55 }))
  good(await send(id, read, { edit: 'setChartText', chart, title: 'Forecast' }))
  const pptx = OfficePackage.open(await given(owner, id))
  const xml = pptx.text(pptx.paths.find((path) => path.startsWith('ppt/charts/chart') && path.endsWith('.xml')) ?? '')
  expect(xml).toContain('<c:gapWidth val="55"')
  expect(xml).toContain('Forecast')
})
it('T03 keeps every edit of a workbook, whose cells are saved one by one [cap:ACTION-EDIT]', async () => {
  const put = (at: string, n: number) => ({ edit: 'setCells', at: 'Sheet1!' + at, values: [[n]] })
  const font = (look: Edit) => ({ edit: 'setStyle', range: 'Sheet1!A1', font: look })
  const id = await create('spreadsheet', [put('A1', 1), put('A2', 2)]),
    read = await agent.read(id, { place: 'Sheet1!A1:A2' })
  for (const each of [put('A1', 3), put('A2', 4), font({ bold: true }), font({ italic: true })])
    good(await send(id, read, each))
  expect(await owner.read(id, { place: 'Sheet1!A1:A2' })).toMatchObject({ cells: [[{ value: 3 }], [{ value: 4 }]] })
  const book = OfficePackage.open(await given(owner, id)).text('xl/styles.xml')
  expect(book).toMatch(/<font>(?=.*?<b\/>)(?=.*?<i\/>)/s)
})
it('T03 keeps the normal chain editable and rejects a colleague’s intervening change [cap:ACTION-EDIT]', async () => {
  const id = await deck(),
    read = await agent.read(id)
  const first = good(await send(id, read, east))
  const next = good(await send(id, first, west))
  expect(await saved(id)).toContain('East | 125\nWest | 270')
  await owner.edit(id, [write('B3', '290')])
  expect(outcome(await send(id, next, east))).toBe('changed_since')
  expect(await saved(id)).toContain('West | 290')
})
it('T03 refuses a second rotation from the same reading of a PDF page [cap:ACTION-EDIT]', async () => {
  const { place, port } = await pdfPlace()
  const server = openOffice(place, { types: [pdfPages()], origin: 'http://127.0.0.1:' + port })
  await server.listen({ port })
  try {
    const { boss, shared } = await company(server, 'press')
    const id = idIn(
      await boss.do('create', {
        type: 'pdf',
        title: 'Pages',
        in: shared,
        from: await sent(boss, 'report.pdf', placedPdf()),
      }),
    )
    const reader = await agentOf(boss)
    const look = await reader.do('fetch', { id, what: 'object', place: 'pdf.pages' })
    const rotate = (angle: number) =>
      reader.send('edit', {
        id,
        changeId: reader.changeId(),
        ...trail(look),
        baseRevision: numberIn(look),
        edits: [{ edit: 'rotatePages', ids: ['3 0 R'], angle }],
      })
    good(await rotate(90))
    expect(outcome(await rotate(180))).toBe('changed_since')
  } finally {
    await server.close()
  }
})
