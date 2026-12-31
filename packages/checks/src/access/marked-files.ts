import { Buffer } from 'node:buffer'
import { Schema } from 'effect'
import { giving } from '@office/core'
import type { Refusal } from '@office/core'
import type { Reply } from '@office/server'
import { documentWith } from '../documents/tracked-document.ts'
import { principalOf, agentOf, good, idIn, listIn, numberIn, type Caller, type Company } from '../server/test-office.ts'
import { withMarkedParts } from './added-parts.ts'
import { words } from './marked-words.ts'

export interface MarkedFiles {
  readonly workspace: string
  readonly folder: string
  readonly book: string
  readonly deck: string
  readonly report: string
  readonly all: readonly string[]
  readonly sheet: string
  readonly changes: readonly string[]
  readonly request: string
  readonly draft: string
  readonly items: readonly string[]
  readonly approval: string
  readonly comment: string
  readonly source: string
  readonly upload: string
  readonly uploadAddress: string
  readonly download: string
}
const w = words,
  binary = { 'content-type': 'application/octet-stream' }
const run = (text: string, look = ''): string => `<w:r>${look}<w:t xml:space="preserve">${text}</w:t></w:r>`,
  by = (id: number): string => `w:id="${id}" w:author="${w.tracker.word}" w:date="2026-11-03T09:00:00Z"`
const reportBody = [
  `<w:p>${run(`Margins ${w.paragraph.word}`)}${run(` ${w.hiddenText.word}`, '<w:rPr><w:vanish/></w:rPr>')}</w:p>`,
  `<w:p>${run('Revenue grew ')}<w:del ${by(1)}><w:r><w:delText>${w.deletedText.word}</w:delText></w:r></w:del><w:ins ${by(2)}>${run(w.inserted.word)}</w:ins></w:p>`,
  `<w:p>${run('Outlook')}</w:p>`,
].join('')
export const filing = (pages: number): Uint8Array =>
  new TextEncoder().encode(
    `%PDF-1.4\n1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj\n2 0 obj << /Type /Pages /Kids [${Array.from({ length: pages }, (_, n) => `${n + 3} 0 R`).join(' ')}] /Count ${pages} >> endobj\n${Array.from({ length: pages }, (_, n) => `${n + 3} 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 100 100] >> endobj\n`).join('')}trailer << /Root 1 0 R >>\n%%EOF\n`,
  )

export async function bytesAt(reply: Reply): Promise<Uint8Array> {
  const answer = await fetch(idIn(reply, 'url'))
  if (answer.status !== 200) throw new Error(`${answer.status}: ${await answer.text()}`)
  return new Uint8Array(await answer.arrayBuffer())
}
export async function sends(who: Caller, name: string, bytes: Uint8Array): Promise<string> {
  const sent = await who.do('upload', { name, size: bytes.length }),
    answer = await fetch(idIn(sent, 'url'), { method: 'PUT', body: Buffer.from(bytes), headers: binary })
  if (answer.status !== 200) throw new Error(`${answer.status}: ${await answer.text()}`)
  return idIn(sent, 'uploadId')
}
export async function sharesWith(owner: Caller, id: string, to: string, role: string): Promise<void> {
  good(
    await owner.approve(
      await owner.send('share', { id, change: { kind: 'give', to, role }, changeId: owner.changeId() }),
    ),
  )
}
export async function takesFrom(owner: Caller, id: string, from: string): Promise<void> {
  good(
    await owner.approve(
      await owner.send('share', { id, change: { kind: 'remove', from }, changeId: owner.changeId() }),
    ),
  )
}

async function arrives(boss: Caller, from: string, type: string, title: string, folder: string): Promise<string> {
  const bytes = withMarkedParts(await bytesAt(await boss.do('download', { id: from, format: 'office' }))),
    ending = { spreadsheet: 'xlsx', deck: 'pptx', document: 'docx' }[type] ?? ''
  return idIn(
    await boss.do('create', {
      type,
      title,
      in: folder,
      asNew: true,
      from: await sends(boss, `${w.upload.word}.${ending}`, bytes),
    }),
  )
}
async function makeBook(boss: Caller, folder: string): Promise<string> {
  const plain = idIn(await boss.do('create', { type: 'spreadsheet', title: 'plain' })),
    at = (cell: string): string => `${w.sheet.word}!${cell}`
  await boss.edit(plain, [
    { edit: 'renameSheet', sheet: 'Sheet1', name: w.sheet.word },
    {
      edit: 'setCells',
      at: at('A1'),
      values: [
        ['Region', 'FY26', 'FY27'],
        [w.cell.word, 4_127, 4_903],
        ['AMER', 250, 260],
        ['Total', '=SUM(B2:B3)', '=SUM(C2:C3)'],
        [`="a ${w.formulaText.word}"`],
      ],
    },
    { edit: 'addSheet', name: w.hiddenSheet.word },
    { edit: 'setCells', at: `${w.hiddenSheet.word}!A1`, values: [[w.hiddenCell.word, 88]] },
    { edit: 'setSheetView', sheet: w.hiddenSheet.word, hidden: true },
    {
      edit: 'setCells',
      at: at('F1'),
      values: [
        ['Name', 'Price'],
        ['One', 1],
        ['Two', 2],
      ],
    },
    { edit: 'setTable', range: at('F1:G3'), name: w.tableName.word },
    { edit: 'setName', name: w.definedName.word, means: at('B2:B3') },
  ])
  await boss.edit(plain, [
    {
      edit: 'addChart',
      on: at('H10'),
      kind: 'column',
      title: w.chartTitle.word,
      name: w.chartName.word,
      data: { range: at('A1:C3') },
    },
  ])
  return arrives(boss, plain, 'spreadsheet', w.bookTitle.word, folder)
}
async function makeDeck(boss: Caller, folder: string): Promise<string> {
  const plain = idIn(await boss.do('create', { type: 'deck', title: 'plain' }))
  await boss.edit(plain, [
    { edit: 'addSlide', layout: 'Title Only', where: 'end', title: `Growth ${w.slide.word}` },
    { edit: 'addSlide', layout: 'Title Only', where: 'end', title: w.hiddenSlide.word },
    { edit: 'setSlide', slide: 'Slide 2', hidden: true },
    {
      edit: 'addShape',
      slide: 'Slide 1',
      kind: 'rect',
      position: { x: 60, y: 120, width: 240, height: 80 },
      text: 'A box',
    },
    {
      edit: 'addChart',
      on: 'Slide 1',
      kind: 'column',
      title: w.deckChart.word,
      data: { labels: ['2024', '2025'], series: [{ name: w.seriesName.word, values: [100, 112] }] },
    },
  ])
  const id = await arrives(boss, plain, 'deck', w.deckTitle.word, folder)
  await boss.edit(id, [{ edit: 'setNotes', slide: 'Slide 1', text: w.speaker.word }])
  return id
}
async function makeReport(boss: Caller, folder: string): Promise<string> {
  const id = idIn(
    await boss.do('create', {
      type: 'document',
      title: w.reportTitle.word,
      in: folder,
      asNew: true,
      from: await sends(boss, `${w.upload.word}.docx`, withMarkedParts(documentWith(reportBody))),
    }),
  )
  await boss.edit(id, [
    { edit: 'addFootnote', at: 'paragraph 3', text: w.footnote.word },
    { edit: 'setHeaderFooter', section: 'all', kind: 'header', pages: 'all', content: [{ paragraph: w.header.word }] },
    {
      edit: 'addTable',
      where: 'end',
      content: [
        ['Segment', '2026'],
        ['Retail', '48'],
      ],
      headingRows: 1,
    },
    { edit: 'addCaption', at: 'table 1', text: w.caption.word },
  ])
  return id
}
const approvalOf = (asked: Reply | Refusal): string => idIn(good(asked), 'approvalUrl').split('/').at(-1) ?? ''
export async function makeMarkedFiles({ boss }: Company, other: Caller): Promise<MarkedFiles> {
  const { id: workspace } = good(await boss.office.settings.addWorkspace(boss.key, w.workspace.word, 'UTC')),
    folder = idIn(await boss.do('create', { type: 'folder', title: w.folder.word, in: workspace }))
  const book = await makeBook(boss, folder),
    deck = await makeDeck(boss, folder),
    report = await makeReport(boss, folder),
    sheet = w.sheet.word,
    agent = await agentOf(boss),
    at = (cell: string): string => `${sheet}!${cell}`
  const source = await sends(boss, `${w.sourceFile.word}.pdf`, filing(3))
  const first = await agent.edit(book, [{ edit: 'setCells', at: at('A9'), values: [[w.past.word]] }]),
    second = await agent.edit(book, [{ edit: 'setCells', at: at('A9'), values: [['gone']] }])
  const named = await boss.edit(book, [{ edit: 'setName', name: w.history.word, means: at('B2') }])
  const third = await boss.edit(book, [{ edit: 'deleteName', name: w.history.word }])
  await boss.edit(book, [
    { edit: 'setNote', cell: at('B3'), text: w.note.word },
    { edit: 'citeSource', at: at('C3'), upload: source, quote: '260', page: 2 },
  ])
  for (const [id, place, word] of [
    [book, at('B2'), w.bookComment],
    [deck, 'Slide 1/Title 1', w.deckComment],
    [report, 'paragraph 1', w.reportComment],
  ] as const)
    await boss.edit(id, [{ edit: 'addComment', at: place, text: word.word }])
  const [comment] = listIn(
    await boss.do('fetch', { id: book, what: 'comments' }),
    'comments',
    Schema.Struct({ id: Schema.String }),
  )
  await boss.edit(deck, [
    { edit: 'linkTo', at: 'Slide 1/Title 1', part: { find: 'Growth' }, artifact: book, address: at('B4') },
  ])
  const look = await agent.read(book, { place: at('B2') }),
    drafted = await agent.do('edit', {
      id: book,
      draft: 'new',
      request: idIn(look, 'request'),
      seen: [idIn(look, 'seen')],
      baseRevision: numberIn(look),
      edits: [
        { edit: 'setCells', at: at('B2'), values: [[5_511]] },
        { edit: 'setCells', at: at('A12'), values: [[w.draft.word]] },
      ],
    }),
    draft = idIn(drafted, 'draft')
  await sharesWith(boss, book, await principalOf(other), 'editor')
  await other.edit(book, [{ edit: 'setCells', at: at('B2'), values: [[6_011]] }])
  await agent.do('merge', { id: book, draft, baseRevision: numberIn(await agent.read(book)) })
  const items = listIn(
    await boss.do('fetch', { id: book, what: 'draft', draft }),
    'clashes',
    giving({ item: Schema.String }),
  ).map((c) => c.item)
  const back = await boss.edit(report, [{ edit: 'setText', at: 'paragraph 3', text: 'x' }])
  await boss.do('undo', { of: [idIn(back, 'change')] })
  const approval = approvalOf(await agent.send('delete', { id: deck, changeId: agent.changeId() })),
    waiting = await boss.do('upload', { name: `${w.upload.word}.pdf`, size: 10 })
  const full = await boss.do('download', { id: book, format: 'office' })
  return {
    workspace,
    folder,
    book,
    deck,
    report,
    all: [book, deck, report],
    sheet,
    changes: [first, second, named, third, drafted, back].map((c) => idIn(c, 'change')),
    request: idIn(first, 'request'),
    draft,
    items,
    approval,
    comment: comment?.id ?? '',
    source,
    upload: idIn(waiting, 'uploadId'),
    uploadAddress: idIn(waiting, 'url'),
    download: idIn(full, 'url'),
  }
}
