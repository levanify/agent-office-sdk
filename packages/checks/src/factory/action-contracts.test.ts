import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving, taking } from '@office/core'
import { original, specification } from '../../factory/expanded/catalog.ts'
import { commands, drift } from '../../factory/expanded/commands.ts'
import { ourRepository } from './small-repository.ts'

it('C02 M04 retains original Office contracts separately from later revisions', async () => {
  const old = Schema.decodeUnknownSync(Schema.Array(specification))(
    JSON.parse(await original(ourRepository, 'specifications.json')),
  ).filter((row) => row.family === 'Lifecycle')
  const actual = commands().filter((row) => row.family === 'Lifecycle')
  const changes = drift(actual, old)
  expect(changes.map((message) => message.split(' ')[0]).sort((a, b) => (a ?? '').localeCompare(b ?? ''))).toEqual([
    'ACTION-CREATE',
    'ACTION-DOWNLOAD',
    'ACTION-EDIT',
    'ACTION-FETCH',
    'ACTION-MERGE',
    'ACTION-RESTORE',
    'ACTION-SEARCH',
    'ACTION-SESSION',
    'ACTION-SHARE',
    'ACTION-UNDO',
  ])
  const priorSession = old.find((row) => row.id === 'ACTION-SESSION')
  if (priorSession === undefined) throw Error('Missing base session')
  const paired = Schema.decodeUnknownSync(Schema.Array(giving(Schema.Struct({ id: Schema.String }).fields)))(
    JSON.parse(await original(ourRepository, 'navigation-action-revisions.json')),
  ).filter((row) => row.id === 'ACTION-SESSION')
  expect(paired).toHaveLength(2)
  const wording = await original(ourRepository, 'navigation-wording-revisions.json')
  const navigation = evolve([priorSession], paired, [], wording)
  expect(navigation[0]?.purpose).toContain('pdf.navigate')
  const folds = Schema.decodeUnknownSync(
    Schema.Array(
      giving(
        Schema.Struct({ id: Schema.Literal('ACTION-SESSION'), field: Schema.Literals(['inputs', 'outputs']) }).fields,
      ),
    ),
  )(JSON.parse(await original(ourRepository, 'folds-action-revisions.json')))
  expect(folds.map((change) => change.field).sort()).toEqual(['inputs', 'outputs'])
  const registered = evolve(navigation, folds, [], await original(ourRepository, 'folds-wording-revisions.json'))
  expect(registered[0]?.purpose).toContain('document.collapse')
  const selections = Schema.decodeUnknownSync(
    Schema.Array(giving(Schema.Struct({ id: Schema.String, field: Schema.Literals(['inputs', 'outputs']) }).fields)),
  )(JSON.parse(await original(ourRepository, 'designs-action-revisions.json'))).filter(
    (row) => row.id === 'ACTION-SESSION',
  )
  expect(selections.map((change) => change.field).sort()).toEqual(['inputs', 'outputs'])
  const shared = evolve(registered, selections, [], await original(ourRepository, 'designs-wording-revisions.json'))
  for (const purpose of ['document.collapse', 'pdf.navigate', 'presentation', 'spreadsheet selection'])
    expect(shared[0]?.purpose).toContain(purpose)
  const dialect = Schema.decodeUnknownSync(
    Schema.Array(
      taking({
        id: Schema.String,
        field: Schema.Literals(['inputs', 'outputs']),
        prior: Schema.String,
        current: Schema.String,
      }),
    ),
  )(JSON.parse(await original(ourRepository, 'brainstorm-action-revisions.json')))
  const live = dialect.filter((row) => row.id === 'ACTION-SESSION')
  expect(live.map((row) => row.field).sort()).toEqual(['inputs', 'outputs'])
  const privateBoards = evolve(shared, live, [], await original(ourRepository, 'brainstorm-wording-revisions.json'))
  for (const purpose of [
    'document.collapse',
    'pdf.navigate',
    'presentation',
    'spreadsheet selection',
    'board.brainstorm',
  ])
    expect(privateBoards[0]?.purpose).toContain(purpose)
  const rooms = Schema.decodeUnknownSync(
    Schema.Array(
      taking({
        id: Schema.String,
        field: Schema.Literals(['inputs', 'outputs']),
        prior: Schema.String,
        current: Schema.String,
      }),
    ),
  )(JSON.parse(await original(ourRepository, 'rooms-action-revisions.json'))).filter(
    (row) => row.id === 'ACTION-SESSION',
  )
  expect(rooms.map((row) => row.field).sort()).toEqual(['inputs', 'outputs'])
  const roomWording = Schema.decodeUnknownSync(
    Schema.Array(taking({ id: Schema.String, prior: Schema.String, current: Schema.String })),
  )(JSON.parse(await original(ourRepository, 'rooms-wording-revisions.json'))).filter(
    (row) => row.id === 'ACTION-SESSION',
  )
  expect(roomWording).toHaveLength(1)
  const breakout = evolve(privateBoards, rooms, [], roomWording)
  for (const purpose of [
    'document.collapse',
    'pdf.navigate',
    'presentation',
    'spreadsheet selection',
    'board.brainstorm',
    'board.breakout',
  ])
    expect(breakout[0]?.purpose).toContain(purpose)
  const documents = evolve(
    breakout,
    await original(ourRepository, 'document-presence-action-revisions.json'),
    [],
    await original(ourRepository, 'document-presence-wording-revisions.json'),
  )
  for (const purpose of [
    'document.collapse',
    'pdf.navigate',
    'presentation',
    'spreadsheet or document selection',
    'board.brainstorm',
    'board.breakout',
  ])
    expect(documents[0]?.purpose).toContain(purpose)
  const release = Schema.decodeUnknownSync(
    Schema.Array(
      taking({
        id: Schema.String,
        field: Schema.Literals(['inputs', 'outputs']),
        prior: Schema.String,
        current: Schema.String,
      }),
    ),
  )(JSON.parse(await original(ourRepository, 'first-release-action-revisions.json')))
  const words = Schema.decodeUnknownSync(Schema.Array(giving({ id: Schema.String })))(
    JSON.parse(await original(ourRepository, 'first-release-wording-revisions.json')),
  )
  const released = (rows: Parameters<typeof evolve>[0], id: string) => {
    const changes = release.filter((row) => row.id === id)
    expect(changes.map((row) => row.field).sort()).toEqual(['inputs', 'outputs'])
    return evolve(
      rows,
      changes,
      [],
      words.filter((row) => row.id === id),
    )
  }
  const left = Schema.decodeUnknownSync(Schema.Array(giving({ id: Schema.String })))(
      JSON.parse(await original(ourRepository, 'moved-out-action-revisions.json')),
    ),
    leftWords = await original(ourRepository, 'moved-out-wording-revisions.json')
  const withoutBoards = (rows: Parameters<typeof evolve>[0], id: string) =>
    evolve(
      rows,
      left.filter((row) => row.id === id),
      [],
      id === 'ACTION-SESSION' ? leftWords : [],
    )
  const session = withoutBoards(released(documents, 'ACTION-SESSION'), 'ACTION-SESSION')
  expect(session[0]?.purpose).toContain('spreadsheet, document or slide selection')
  expect(session[0]?.purpose).not.toContain('board')
  expect(
    drift(
      actual.filter((row) => row.id === 'ACTION-SESSION'),
      session,
    ),
  ).toEqual([])
  const revisions = await original(ourRepository, 'action-revisions.json')
  expect(revisions).toContain('ACTION-FETCH')
  const contacts = evolve(old, await original(ourRepository, 'contact-revisions.json'))
  const current = actual.find((row) => row.id === 'ACTION-DOWNLOAD')
  const priorDownload = contacts.find((row) => row.id === 'ACTION-DOWNLOAD')
  expect(priorDownload?.inputs).toBe(
    'viewer request under schema cff98056920d83a71335465be69044811f977f2fab1e171f52c360db577db228',
  )
  const delimited = evolve(
    contacts,
    await original(ourRepository, 'delimited-action-revisions.json'),
    [],
    await original(ourRepository, 'delimited-wording-revisions.json'),
  )
  const next = delimited.find((row) => row.id === 'ACTION-DOWNLOAD')
  expect(next?.purpose).toBe('Get a link to the Office file, a PDF, a picture, a CSV or a TSV')
  expect(next?.outputs).toBe(priorDownload?.outputs)
  expect(next?.inputs).toBe(
    'viewer request under schema 1ea06d1e36eadc19a2f11c7114e1646a5faa93040a6da29c599a7276012ef4c3',
  )
  const workflows = Schema.decodeUnknownSync(
    Schema.Array(
      taking({
        id: Schema.String,
        field: Schema.Literals(['inputs', 'outputs']),
        prior: Schema.String,
        current: Schema.String,
      }),
    ),
  )(JSON.parse(await original(ourRepository, 'pdf-workflows-action-revisions.json')))
  const download = workflows.filter((item) => item.id === 'ACTION-DOWNLOAD')
  expect(download.map((item) => item.field)).toEqual(['inputs', 'outputs'])
  const formats = evolve(delimited, download, [], await original(ourRepository, 'pdf-workflows-wording-revisions.json'))
  const extended = formats.find((row) => row.id === 'ACTION-DOWNLOAD')
  expect(extended?.purpose).toBe('Get a link to the Office file, a PDF, a picture, a CSV, a TSV or an ODS workbook')
  expect(extended?.inputs).toBe(
    'viewer request under schema acdd47de3f6d790900a36108ba03a4bd3883e26898857830c29831c4b2eb3166',
  )
  const formatChanges = Schema.decodeUnknownSync(
    Schema.Array(
      taking({
        id: Schema.String,
        field: Schema.Literals(['inputs', 'outputs']),
        prior: Schema.String,
        current: Schema.String,
      }),
    ),
  )(JSON.parse(await original(ourRepository, 'page-xls-action-revisions.json')))
  const binary = formatChanges.filter((row) => row.id === 'ACTION-DOWNLOAD')
  expect(binary.map((r) => r.field)).toEqual(['inputs'])
  const legacy = evolve(formats, binary, [], await original(ourRepository, 'page-xls-wording-revisions.json')).find(
    (row) => row.id === 'ACTION-DOWNLOAD',
  )
  expect(legacy?.purpose).toBe(
    'Get a link to the Office file, a PDF, a picture, a CSV, a TSV, an ODS workbook or an Excel 97–2003 XLS copy',
  )
  expect(legacy?.inputs).toBe(
    'viewer request under schema d0560949a027cf31f7cea51f322fb1c30f4c6fa8b9b9eb9607a4d3bc2b576116',
  )
  expect(legacy?.outputs).toEqual(extended?.outputs)
  if (!legacy) throw Error('Missing XLS request')
  const settings = dialect.filter((row) => row.id === 'ACTION-DOWNLOAD')
  expect(settings.map((row) => row.field)).toEqual(['inputs'])
  const tableText = evolve([legacy], settings)
  expect(tableText[0]?.inputs).toBe(
    'viewer request under schema 356dcf75c3f1d2f9306a3385861fcbe922dd9bf3a531d18b30110303f5aa3ba3',
  )
  expect(tableText[0]?.purpose).toBe(legacy.purpose)
  const binaryBook = Schema.decodeUnknownSync(
    Schema.Array(
      taking({
        id: Schema.String,
        field: Schema.Literals(['inputs', 'outputs']),
        prior: Schema.String,
        current: Schema.String,
      }),
    ),
  )(JSON.parse(await original(ourRepository, 'binary-book-action-revisions.json')))
  expect(binaryBook.map(({ id, field }) => [id, field])).toEqual([['ACTION-DOWNLOAD', 'inputs']])
  const book = evolve(tableText, binaryBook, [], await original(ourRepository, 'binary-book-wording-revisions.json'))
  expect(book[0]?.inputs).toBe(
    'viewer request under schema 37a4754f02b3cdb6149e0d2c6a884e6d828489871108474ef6fb6ecad76ae2f9',
  )
  expect(book[0]?.purpose).toBe(
    'Get a link to the Office file, a PDF, a picture, a CSV, a TSV, an ODS workbook or an Excel XLS or XLSB copy',
  )
  const copies = evolve(
    book,
    await original(ourRepository, 'document-copies-action-revisions.json'),
    [],
    await original(ourRepository, 'document-copies-wording-revisions.json'),
  )
  expect(copies[0]?.inputs).toBe(
    'viewer request under schema bf1a5ec6d3aae8bf7993ea164876b36d4bf1307ab0bcbb698c7dc60772744fd0',
  )
  expect(copies[0]?.purpose).toBe(
    'Get a link to the Office file, a PDF, a picture, a CSV, a TSV, an ODS, XLS or XLSB copy of a spreadsheet, or a DOC, ODT, RTF or HTML copy of a document',
  )
  expect(copies[0]?.outputs).toEqual(extended?.outputs)
  expect(withoutBoards(released(copies, 'ACTION-DOWNLOAD'), 'ACTION-DOWNLOAD')).toEqual([current])
})

import { evolve } from '../../factory/expanded/action-contracts.ts'
it('M04 refuses an unrelated action, out-of-order, unchanged or replayed revisions and retains role checks', async () => {
  const old = Schema.decodeUnknownSync(Schema.Array(specification))(
    JSON.parse(await original(ourRepository, 'specifications.json')),
  )
  const source = old.find((row) => row.id === 'ACTION-CREATE')
  if (source === undefined) throw Error('No create contract')
  const first = { id: source.id, field: 'inputs', prior: source.inputs.slice(-64), current: 'a'.repeat(64) }
  for (const changes of [
    [first, first],
    [{ ...first, prior: first.current, current: first.prior }],
    [{ ...first, current: first.prior }],
    [{ ...first, id: 'CMD-CREATE' }],
    [{ ...first, field: 'purpose' }],
  ])
    expect(() => evolve(old, changes)).toThrow()
  const contracts = evolve([source], [first])
  expect(drift([source], contracts)).toContain('ACTION-CREATE changed contract')
  expect(
    drift(
      contracts.map((item) => ({ ...item, inputs: 'admin request under schema ' + first.current })),
      contracts,
    ),
  ).toContain('ACTION-CREATE changed contract')
  expect(source.inputs.endsWith(first.prior)).toBe(true)
})
