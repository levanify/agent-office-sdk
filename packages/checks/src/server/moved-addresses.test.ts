import type { Reply } from '@office/server'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { agentOf, good, idIn, joins, numberIn, saying, type Caller } from './test-office.ts'
import { agentsOffice, type AgentsOffice } from './working-agent.ts'

type Edit = Readonly<Record<string, unknown>>
const paragraphs = (where: string, words: readonly string[]) => ({
  edit: 'insertBlocks',
  where,
  blocks: words.map((paragraph) => ({ paragraph })),
})
const chart = (title: string, value: number, where: string) => ({
  edit: 'addChart',
  where,
  kind: 'column',
  title,
  data: { labels: ['2026'], series: [{ name: 'EUR million', values: [value] }] },
})
const write = (at: string, value: string | number) => ({ edit: 'setCells', at, values: [[value]] })
const rowOnTop = { edit: 'insertRows', before: 'Sheet1!1', count: 1 }
const farAway = write('Sheet1!F9', 1)

describe('every address of an edit after somebody else has moved places', () => {
  let office: AgentsOffice, ann: Caller, mia: Caller, agent: Caller
  beforeAll(async () => {
    office = await agentsOffice()
    ann = office.acme.boss
    mia = await joins(office.its.office, office.acme, 'mia', 'editor')
    agent = await agentOf(ann)
  }, 60_000)
  afterAll(async () => {
    await office.close()
  })
  const made = async (type: string, edits: readonly Edit[]): Promise<string> => {
    const id = idIn(await ann.do('create', { type, title: 'Report', in: office.acme.shared }))
    for (const one of edits) await ann.edit(id, [one])
    return id
  }
  const report = () => made('document', [paragraphs('end', ['Revenue', 'Costs', 'Outlook'])])
  const plan = () =>
    made('spreadsheet', [
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Revenue', 52],
          ['Costs', 31],
          ['Outlook', 70],
        ],
      },
    ])
  const trail = (look: Reply) => ({ request: idIn(look, 'request'), seen: [idIn(look, 'seen')] })
  const send = (id: string, look: Reply, edit: Edit) =>
    agent.send('edit', {
      id,
      changeId: agent.changeId(),
      ...trail(look),
      baseRevision: numberIn(look),
      edits: [edit],
    })
  const afterMove = async (id: string, read: Edit, move: Edit, first: Edit): Promise<Reply> => {
    const look = await agent.read(id, read)
    await mia.edit(id, [move])
    return good(await send(id, look, first))
  }
  const cells = { place: 'Sheet1!A1:B3' }

  const inReportAfterCover = async (edit: Edit) => {
    const id = await report()
    const next = await afterMove(id, {}, paragraphs('start', ['Cover']), {
      edit: 'setText',
      at: 'paragraph 3',
      text: 'Outlook 2027',
    })
    return send(id, next, edit)
  }
  const wasAnother = { refused: 'changed_since', message: saying('paragraph 2 was') }

  it('E03 never deletes another paragraph than the one that the agent read [cap:ACTION-EDIT]', async () => {
    expect(await inReportAfterCover({ edit: 'deleteBlocks', blocks: ['paragraph 2'] })).toMatchObject(wasAnother)
  })
  it('E03 never moves another paragraph than the one that the agent read [cap:ACTION-EDIT]', async () => {
    expect(await inReportAfterCover({ edit: 'moveBlocks', blocks: ['paragraph 2'], where: 'end' })).toMatchObject(
      wasAnother,
    )
  })
  it('E03 never joins another paragraph than the one that the agent read [cap:ACTION-EDIT]', async () => {
    expect(
      await inReportAfterCover({ edit: 'joinParagraphs', first: 'paragraph 2', second: 'paragraph 3' }),
    ).toMatchObject(wasAnother)
  })
  it('E03 never makes a list of another paragraph than the one that the agent read [cap:ACTION-EDIT]', async () => {
    expect(await inReportAfterCover({ edit: 'setList', paragraphs: ['paragraph 2'], list: 'bullet' })).toMatchObject(
      wasAnother,
    )
  })
  it('E03 never gives the numbers of one chart in a document to another [cap:ACTION-EDIT]', async () => {
    const id = await made('document', [
      paragraphs('end', ['Report']),
      chart('Revenue', 52, 'end'),
      chart('Costs', 31, 'end'),
    ])
    const next = await afterMove(id, {}, chart('Cover', 9, 'start'), {
      edit: 'setText',
      at: 'paragraph 1',
      text: 'Report 2027',
    })
    const data = { labels: ['2026'], series: [{ name: 'EUR million', values: [39] }] }
    expect(await send(id, next, { edit: 'setChartData', chart: 'chart 2', data })).toMatchObject({
      refused: 'changed_since',
      message: saying('chart 2 was'),
    })
  })
  it('E03 never writes a note beside another row than the one that the agent read [cap:ACTION-EDIT]', async () => {
    const id = await plan()
    const next = await afterMove(id, cells, rowOnTop, farAway)
    expect(await send(id, next, write('Sheet1!C2', 'Costs are audited'))).toMatchObject({
      refused: 'changed_since',
      message: saying('Sheet1!C2 has moved to Sheet1!C3'),
    })
  })
  it('E03 never saves a formula that points to another cell than the one that the agent read [cap:ACTION-EDIT]', async () => {
    const id = await plan()
    const next = await afterMove(id, cells, rowOnTop, farAway)
    expect(await send(id, next, write('Sheet1!H30', '=SUM(B1:B2)*2'))).toMatchObject({
      refused: 'changed_since',
      message: saying('Sheet1!B1:B2 has moved to Sheet1!B2:B3'),
    })
  })
  it('E03 accepts the new addresses once the agent has read them [cap:ACTION-EDIT]', async () => {
    const id = await plan()
    const next = await afterMove(id, cells, rowOnTop, farAway)
    const again = await agent.read(id, { place: 'Sheet1!A1:B4', ...trail(next) })
    for (const edit of [
      write('Sheet1!A1', 'EUR million'),
      write('Sheet1!C3', 'Costs are audited'),
      write('Sheet1!H30', '=B3*2'),
    ])
      expect(await send(id, again, edit)).toMatchObject({ status: 'done' })
  })
  it('E03 leaves words alone that only look like an address [cap:ACTION-EDIT]', async () => {
    const id = await plan()
    const next = await afterMove(id, cells, rowOnTop, farAway)
    expect(await send(id, next, write('Sheet1!H30', 'B2'))).toMatchObject({ status: 'done' })
    expect(await send(id, next, write('Sheet1!H31', '="B2 is "&LEN("B2")'))).toMatchObject({ status: 'done' })
  })
  it('E03 lets the agent go on with the new addresses after its own insertion [cap:ACTION-EDIT]', async () => {
    const sheet = await plan(),
      table = await agent.read(sheet, cells),
      moved = good(await send(sheet, table, rowOnTop))
    expect(await send(sheet, moved, write('Sheet1!C3', 'Costs are audited'))).toMatchObject({ status: 'done' })
    const text = await report(),
      look = await agent.read(text),
      longer = good(await send(text, look, paragraphs('start', ['Cover'])))
    expect(await send(text, longer, { edit: 'deleteBlocks', blocks: ['paragraph 3'] })).toMatchObject({
      status: 'done',
    })
    const left = await ann.read(text)
    expect(JSON.stringify(left)).not.toContain('"Costs"')
  })
})
