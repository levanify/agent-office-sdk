import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Result, Schema } from 'effect'
import { giving, readAs, jsonSchema } from '@office/core'
import { deck } from '@office/deck'
import { doc } from '@office/doc'
import { sheet } from '@office/sheet'
import { good, idIn, listIn, matching, saying } from './test-office.ts'
import { agentsOffice, Changed, model, slide, type AgentsOffice, type WorkingAgent } from './working-agent.ts'

const Edit = Schema.Struct({ name: Schema.String, does: Schema.String, takes: Schema.String, example: Schema.Unknown }),
  Property = giving({ properties: Schema.optional(Schema.Record(Schema.String, Schema.Unknown)) })
const fieldsOf = (shape: unknown): readonly string[] => {
  if (Array.isArray(shape)) return shape.flatMap(fieldsOf)
  if (typeof shape !== 'object' || shape === null) return []
  const its = readAs(Property, shape),
    here = Result.isSuccess(its) ? Object.keys(its.success.properties ?? {}) : []
  return [...here, ...Object.values(shape).flatMap(fieldsOf)]
}
const asked = {
  spreadsheet: {
    edits: [
      'setCells',
      'setStyle',
      'fillCells',
      'addSheet',
      'renameSheet',
      'setSheetView',
      'setSize',
      'setSensitivityTable',
      'setName',
      'citeSource',
      'setPageSetup',
      'mergeCells',
      'addChart',
      'setNote',
    ],
    of: sheet,
    most: 16_000,
    all: 46_000,
  },
  deck: {
    edits: [
      'addSlide',
      'addTable',
      'linkTo',
      'updateLinks',
      'setText',
      'addShape',
      'setTableCells',
      'setTableLayout',
      'setPosition',
      'setTextStyle',
      'setFooter',
      'setNotes',
      'setShapeStyle',
      'setParagraphStyle',
      'citeSource',
      'setAxis',
      'setSeries',
      'setChartText',
    ],
    of: deck,
    most: 22_000,
    all: 38_000,
  },
  document: {
    edits: [
      'setText',
      'insertBlocks',
      'addFootnote',
      'addChart',
      'addCaption',
      'setNamedStyle',
      'setHeaderFooter',
      'setTableCells',
      'setTableLayout',
      'addReference',
      'setSection',
      'addTable',
    ],
    of: doc,
    most: 17_000,
    all: 40_000,
  },
} as const
describe('what an agent reads is short, in order and complete', () => {
  let office: AgentsOffice, agent: WorkingAgent
  const ids = new Map<string, string>(),
    id = (type: string): string => ids.get(type) ?? ''
  beforeAll(async () => {
    office = await agentsOffice()
    agent = await office.agentFor(office.acme.boss)
    ids.set('spreadsheet', await agent.makes('spreadsheet', 'Model', model))
    ids.set('deck', await agent.makes('deck', 'Deck', slide(id('spreadsheet'))))
    ids.set(
      'document',
      await agent.makes('document', 'Memo', [
        { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Revenue was 300 in 2026' }] },
      ]),
    )
  }, 100_000)
  afterAll(async () => {
    await office.close()
  })

  const catalogLength = async (type: keyof typeof asked): Promise<number> => {
    const { edits, of, most } = asked[type]
    const privateNames = of.edits.filter((e) => e.role === 'owner').map((e) => e.name)
    expect(privateNames).toEqual(type === 'spreadsheet' ? ['rangePolicy'] : type === 'document' ? ['form'] : [])
    const advertised = of.edits.filter((e) => e.role !== 'owner')
    const has = advertised.map((e) => e.name)
    const discovery = await agent.does('fetch', { id: id(type), what: 'edits' })
    expect(
      listIn(discovery, 'edits', Schema.Struct({ name: Schema.String }))
        .map((e) => e.name)
        .sort(),
    ).toEqual([...has].sort())
    for (const place of privateNames)
      expect(await agent.tries('fetch', { id: id(type), what: 'edits', place })).toHaveProperty('refused', 'invalid')
    const names = edits.filter((e) => has.includes(e)),
      reply = await agent.does('fetch', { id: id(type), what: 'edits', place: names.join(' ') }),
      said = JSON.stringify({ edits: reply['edits'], shared: reply['shared'] })
    expect(names).toEqual(edits)
    expect(said.length).toBeLessThan(most)
    const partly = await agent.does('fetch', { id: id(type), what: 'edits', place: `${has[0]} noSuchEdit` })
    expect(listIn(partly, 'edits', Schema.Struct({ name: Schema.String })).map(({ name }) => name)).toEqual([has[0]])
    expect(partly['notThere']).toContain('noSuchEdit')
    const whole = await agent.does('fetch', { id: id(type), what: 'edits', place: has.join(' ') }),
      listed = listIn(whole, 'edits', Edit),
      text = JSON.stringify({ edits: whole['edits'], shared: whole['shared'] })
    expect(listed.map((e) => e.name).sort()).toEqual([...has].sort())
    for (const edit of advertised.filter((e) => e.name !== 'rename')) {
      expect(listed.find((l) => l.name === edit.name)?.example).toEqual(
        Object.assign({ edit: edit.name }, edit.example),
      )
      for (const field of fieldsOf(jsonSchema(edit.input, 'input')))
        expect(text, `${edit.name} ${field}`).toMatch(new RegExp(`\\b${field}\\b`))
    }
    return text.length
  }
  it('T20 T18 describes the edits of a spreadsheet within a limit, with every field and an example that works', async () => {
    expect(await catalogLength('spreadsheet')).toBeLessThan(asked.spreadsheet.all)
  }, 60_000)
  it('T20 T18 describes the edits of a deck within a limit, with every field and an example that works', async () => {
    expect(await catalogLength('deck')).toBeLessThan(asked.deck.all)
  }, 60_000)
  it('T20 T18 describes the edits of a document within a limit, with every field and an example that works', async () => {
    expect(await catalogLength('document')).toBeLessThan(asked.document.all)
  }, 60_000)
  it('T18 L05 names the place that a source was given to, in every type', async () => {
    const web = 'https://example.com/report',
      places = { spreadsheet: 'Sheet1!B5', deck: 'Slide 1/Title 1', document: 'paragraph 1' }
    for (const [type, at] of Object.entries(places))
      expect(
        listIn(await agent.edits(id(type), [{ edit: 'citeSource', at, web }]), 'changes', Changed).map((c) => c.place),
        type,
      ).toEqual([saying(at)])
  }, 60_000)
  it('T18 L01 says each place once, however often an edit touched it, and each number that moved in one paragraph', async () => {
    const book = await agent.makes('spreadsheet', 'Two numbers', [
        { edit: 'setCells', at: 'Sheet1!A1', values: [[10], [20]] },
      ]),
      link = (at: string, find: string, address: string) => ({
        edit: 'linkTo',
        at,
        part: { find },
        artifact: book,
        address,
      })
    const deckId = idIn(await agent.does('create', { type: 'deck', title: 'Once' })),
      added = await agent.edits(deckId, [
        { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'XX and YY' },
        link('Slide 1/Title 1', 'XX', 'Sheet1!A1'),
        link('Slide 1/Title 1', 'YY', 'Sheet1!A2'),
      ])
    expect(listIn(added, 'changes', Changed).map((c) => c.place)).toEqual(['Slide 1', 'Slide 1/Title 1'])
    const memo = await agent.makes('document', 'Both', [
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'From XX to YY' }] },
      link('paragraph 1', 'XX', 'Sheet1!A1'),
      link('paragraph 1', 'YY', 'Sheet1!A2'),
    ])
    await agent.edits(book, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[11], [22]] }])
    for (const id of [deckId, memo])
      expect(
        listIn(await agent.edits(id, [{ edit: 'updateLinks', links: 'all' }]), 'changes', Changed).map((c) => [
          c.was,
          c.text,
        ]),
      ).toEqual([
        ['10', '11'],
        ['20', '22'],
      ])
  }, 60_000)
  it('T18 says in one line when the notes of a slide still hold the words that were replaced', async () => {
    const id = await agent.makes('deck', 'Notes', [
        { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Outlook for 2025' },
        { edit: 'setNotes', slide: 'Slide 1', text: 'The 2025 harvest' },
      ]),
      swap = (find: string, replacement: string) => ({ edit: 'replaceText', find, replacement })
    expect((await agent.edits(id, [swap('2025', '2026')]))['notes']).toEqual([saying('Slide 1')])
    expect((await agent.edits(id, [swap('2026', '2027')]))['notes']).toBeUndefined()
  }, 60_000)
  it('T18 says an empty cell in one word', async () => {
    const { cells } = await agent.reads(id('spreadsheet'), 'Sheet1!B1:C2')
    expect(cells).toEqual([
      [{ state: 'empty' }, { state: 'empty' }],
      [
        { state: 'typed', value: '2026' },
        { state: 'typed', value: 'Remark' },
      ],
    ])
  }, 60_000)
  it('T04 T18 says in the history what was done and where', async () => {
    const says = listIn(
      await agent.does('fetch', { id: id('spreadsheet'), what: 'history' }),
      'changes',
      giving({ says: Schema.String }),
    ).map((c) => c.says)
    expect(says).toContainEqual(expect.stringMatching(/setCells Sheet1!A1; setStyle Sheet1!B4/))
  }, 60_000)
  it('F11 does not call a number different that differs only in the last digits', async () => {
    const from = Number(
      (
        await agent.edits(id('spreadsheet'), [
          {
            edit: 'setCells',
            at: 'Sheet1!E1',
            values: [
              [0.1, '=E1+E2'],
              [0.2, null],
              [1, null],
            ],
          },
        ])
      )['revision'],
    )
    await agent.edits(id('spreadsheet'), [{ edit: 'setCells', at: 'Sheet1!E1', values: [[0.15], [0.15], [2]] }])
    const places = listIn(
      await agent.does('fetch', { id: id('spreadsheet'), what: 'comparison', since: from }),
      'differences',
      giving({ place: Schema.String }),
    )
    expect(places.map((p) => p.place)).toEqual(['Sheet1!E1', 'Sheet1!E2', 'Sheet1!E3'])
  }, 60_000)
  it('T18 shows the largest moves first, counts the others, and says in few words what it wrote', async () => {
    const rows = Array.from({ length: 400 }, (_, i) => [i + 1, `=A${i + 1}*$F$1`]),
      book = await agent.makes('spreadsheet', 'Long', [
        { edit: 'setCells', at: 'Sheet1!F1', values: [[2]] },
        { edit: 'setCells', at: 'Sheet1!A1', values: rows },
      ])
    const other = await office.agentFor(office.acme.boss)
    other.knows(book, Number((await other.reads(book, 'Sheet1!B7'))['revision']))
    const reply = good(await other.triesEdits(book, [{ edit: 'setCells', at: 'Sheet1!F1', values: [[3]] }])),
      changes = listIn(reply, 'changes', Changed)
    expect(changes[0]).toMatchObject({ place: 'Sheet1!B7', was: '14', now: { value: 21 } })
    expect(changes.length).toBeLessThan(110)
    expect(reply).toMatchObject({ moved: 400, notes: [matching(/^\d+ more places changed/)] })
    expect(JSON.stringify(reply).length).toBeLessThan(16_000)
  }, 60_000)
})
