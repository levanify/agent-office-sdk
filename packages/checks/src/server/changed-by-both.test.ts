import { relationsPath } from '@office/ooxml'
import { saveSnapshot } from '@office/sheet'
import { madeFile, opened, partIn, rewritten, written } from '../../../sheet/src/file/made-file.ts'
import { openSheet } from '../../../sheet/src/changing/on-the-rich-workbook.ts'
import { doing, type Asked } from '../../../sheet/src/changing/trying-edits.ts'
import { savedByExcel } from '../../../sheet/src/returned/excel-saves.ts'
import { rewrittenByOffice } from '../../../deck/src/returned/rewritten-by-office.ts'
import { savedByWord } from '../../../doc/src/returned/word-saves.ts'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { good, idIn, listIn, saying, type Caller } from './test-office.ts'
import {
  cellsIn,
  clashesIn,
  eitherSide,
  given,
  inOffice,
  merges,
  openFiles,
  sendBack,
  sent,
  settles,
  sheetWith,
  textsOf,
  type Files,
} from './changed-in-office.ts'

const inExcel = (bytes: Uint8Array, ...edits: readonly Asked[]): Uint8Array =>
  savedByExcel(written(doing(openSheet(saveSnapshot(opened(bytes))), ...edits).reader).bytes)
const Sources = Schema.Array(giving({ id: Schema.String, state: Schema.String, from: Schema.String }))
describe('a file that both changed, in Office and here', () => {
  let files: Files
  beforeAll(async () => {
    files = await openFiles()
  }, 90_000)
  afterAll(async () => {
    await files.close()
  }, 60_000)
  const draftOf = async (who: Caller, ending: 'xlsx' | 'pptx' | 'docx', bytes: Uint8Array): Promise<string> =>
    idIn(good(await sendBack(who, ending, bytes)), 'draft')

  it('F11 E09 takes a deck back from PowerPoint while others work on it', async () => {
    const { boss, mia, acme } = files,
      id = idIn(await boss.do('create', { type: 'deck', title: 'Pitch', in: acme.shared }))
    await boss.edit(id, [
      { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Revenue grew 12%' },
      { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'What comes next' },
      { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Thank you' },
    ])
    const bytes = await given(boss, id),
      there = rewrittenByOffice(
        inOffice(bytes, (text, path) =>
          path.includes('slides/slide')
            ? text.replace('Revenue grew 12%', 'Revenue grew 15%').replace('Thank you', 'Questions')
            : text,
        ),
      )
    await mia.edit(id, [
      { edit: 'setText', at: 'Slide 2/Title 1', text: 'Next year' },
      { edit: 'setText', at: 'Slide 3/Title 1', text: 'Many thanks' },
      { edit: 'addSlide', layout: 'Title Only', where: 'start', title: 'Cover' },
    ])
    const draft = await draftOf(boss, 'pptx', there)
    expect(await merges(boss, id, draft)).toMatchObject({ status: 'needs_review' })
    expect((await clashesIn(boss, id, draft)).filter((c) => c.choices.length === 2).map((c) => c.place)).toEqual([
      'Slide 4/Title 1',
    ])
    await settles(boss, id, draft, eitherSide('main'))
    expect(await textsOf(mia, id)).toEqual(['Cover', 'Revenue grew 15%', 'Next year', 'Many thanks'])
  })
  it('F11 E09 takes a document back from Word while others work on it', async () => {
    const { boss, mia, acme } = files,
      id = idIn(await boss.do('create', { type: 'document', title: 'Report', in: acme.shared }))
    await boss.edit(id, [
      {
        edit: 'insertBlocks',
        where: 'start',
        blocks: [
          { paragraph: 'Results', named: 'Heading 1' },
          { paragraph: 'Revenue grew 12% this year.' },
          { paragraph: 'Nothing changes next year.' },
          { paragraph: 'We thank our team.' },
        ],
      },
    ])
    const bytes = await given(boss, id),
      there = savedByWord(
        inOffice(bytes, (text, path) =>
          path === 'word/document.xml' ? text.replace('12%', '15%').replace('Nothing changes', 'Little changes') : text,
        ),
      )
    await mia.edit(id, [
      { edit: 'setText', at: 'paragraph 3', text: 'Nothing changes soon.' },
      { edit: 'insertBlocks', where: 'start', blocks: [{ paragraph: 'Draft for the board' }] },
      { edit: 'replaceText', find: 'our team', replacement: 'our people' },
    ])
    const draft = await draftOf(boss, 'docx', there)
    expect(await merges(boss, id, draft)).toMatchObject({ status: 'needs_review' })
    expect((await clashesIn(boss, id, draft)).filter((c) => c.choices.length > 1).map((c) => c.place)).toEqual([
      'paragraph 4',
    ])
    await settles(boss, id, draft, eitherSide('main'))
    expect((await textsOf(mia, id)).filter((t) => t !== '')).toEqual([
      'Draft for the board',
      'Results',
      'Revenue grew 15% this year.',
      'Nothing changes soon.',
      'We thank our people.',
    ])
  })
  it('E11 proposes one sentence of both, and keeps what each did to it', async () => {
    const { boss, mia, acme } = files,
      id = idIn(await boss.do('create', { type: 'document', title: 'One sentence', in: acme.shared }))
    await boss.edit(id, [
      {
        edit: 'insertBlocks',
        where: 'start',
        blocks: [{ paragraph: 'Revenue grew 12% this year, and costs fell.' }, { paragraph: 'The end.' }],
      },
    ])
    const draft = idIn(
      await boss.edit(
        id,
        [
          { edit: 'replaceText', find: 'fell', replacement: 'fell sharply' },
          { edit: 'moveBlocks', blocks: ['paragraph 1'], where: 'end' },
        ],
        { draft: 'new' },
      ),
      'draft',
    )
    await mia.edit(id, [{ edit: 'replaceText', find: '12%', replacement: '13%' }])
    expect(await merges(boss, id, draft)).toMatchObject({ status: 'needs_review' })
    expect((await clashesIn(mia, id, draft)).filter((c) => c.choices.length > 1)).toMatchObject([
      { choices: ['main', 'draft', 'both'], merged: { value: 'Revenue grew 13% this year, and costs fell sharply.' } },
    ])
    await settles(mia, id, draft, ({ choices }) => choices.at(-1) ?? '')
    expect((await textsOf(mia, id)).filter((t) => t !== '')).toEqual([
      'The end.',
      'Revenue grew 13% this year, and costs fell sharply.',
    ])
  })
  it('F11 L03 keeps the link of another file on a row that was renamed, got a new number and moved down, or flags it', async () => {
    const { boss, acme } = files,
      rows = [
        ['Line', 'FY26', 'Owner'],
        ['Rent', 10, 'Ann Lee'],
        ['Travel', 20, 'Bo Chen'],
        ['Cloud', 30, 'Cy Diaz'],
        ['Legal', 40, 'Di Evans'],
      ],
      source = await sheetWith(boss, 'Costs', rows, acme.shared),
      to = await sheetWith(boss, 'Reads costs', [['Travel']], acme.shared)
    const look = await boss.read(to)
    good(
      await boss.send('edit', {
        id: to,
        changeId: boss.changeId(),
        request: idIn(look, 'request'),
        seen: [idIn(look, 'seen')],
        baseRevision: 1,
        edits: [{ edit: 'linkTo', at: 'Sheet1!B1', artifact: source, address: 'Sheet1!B3' }],
      }),
    )
    const bytes = inExcel(
        await given(boss, source),
        { edit: 'insertRows', before: 'Sheet1!5' },
        { edit: 'setCells', at: 'Sheet1!A5', values: [['Trips', 12, 'Bo Chen']] },
        { edit: 'deleteRows', rows: 'Sheet1!3:3' },
      ),
      draft = await draftOf(boss, 'xlsx', bytes)
    await settles(boss, source, draft, eitherSide('draft'))
    expect(await cellsIn(boss, source, 'Sheet1!A2:B5')).toEqual([
      ['Rent', 10],
      ['Cloud', 30],
      ['Trips', 12],
      ['Legal', 40],
    ])
    const told: (string | undefined)[] = [],
      trace = async (): Promise<unknown> => {
        const [one] = Schema.decodeUnknownSync(Sources)(
          (await boss.do('fetch', { id: to, what: 'trace', place: 'Sheet1!B1' }))['sources'],
        )
        told.push(one?.state)
        return one
      }
    await expect
      .poll(trace, { timeout: 120_000, interval: 500 })
      .toMatchObject({ id: source, state: 'gone', from: saying('Sheet1!B3') })
    expect(told.filter((state) => state !== 'gone' && state !== 'not_checked_yet')).toEqual([])
    expect((await boss.read(to, { place: 'Sheet1!B1' }))['cells']).toMatchObject([[{ error: '#REF!' }]])
  }, 180_000)
  it('F11 asks, and does not guess, when one of two equal rows was changed in Excel and one here', async () => {
    const { boss, mia, acme } = files,
      id = await sheetWith(
        boss,
        'Twins',
        [
          ['Line', 'FY26'],
          ['Other', 5],
          ['Rent', 10],
          ['Other', 5],
          ['Total', '=SUM(B2:B4)'],
        ],
        acme.shared,
      ),
      bytes = inExcel(await given(boss, id), { edit: 'setCells', at: 'Sheet1!B4', values: [[7]] })
    await mia.edit(id, [{ edit: 'setCells', at: 'Sheet1!B2', values: [[6]] }])
    const draft = await draftOf(boss, 'xlsx', bytes)
    expect(await merges(boss, id, draft)).toMatchObject({ status: 'needs_review' })
    expect((await clashesIn(boss, id, draft)).map((c) => c.place)).toContain('Sheet1!2:2')
    expect(await cellsIn(boss, id, 'Sheet1!B2:B5')).toEqual([[6], [10], [5], [21]])
  })
  it('F11 L09 keeps links and comments through a round in Excel, where both changed the rows around them', async () => {
    const { boss, mia, acme } = files,
      source = await sheetWith(boss, 'Origin', [['Rate', 4]], acme.shared),
      id = await sheetWith(
        boss,
        'Linked',
        [
          ['Line', 'FY26'],
          ['Rent', 10],
          ['Rate', 0],
          ['Cloud', 30],
        ],
        acme.shared,
      ),
      look = await boss.read(id)
    good(
      await boss.send('edit', {
        id,
        changeId: boss.changeId(),
        request: idIn(look, 'request'),
        seen: [idIn(look, 'seen')],
        baseRevision: 1,
        edits: [
          { edit: 'linkTo', at: 'Sheet1!B3', artifact: source, address: 'Sheet1!B1' },
          { edit: 'addComment', at: 'Sheet1!B4', text: 'Too much?' },
        ],
      }),
    )
    const bytes = inExcel(
      await given(boss, id),
      { edit: 'insertRows', before: 'Sheet1!2', values: [['From Excel', 1]] },
      { edit: 'setCells', at: 'Sheet1!B5', values: [[31]] },
    )
    await mia.edit(id, [
      {
        edit: 'insertRows',
        before: 'Sheet1!3',
        count: 2,
        values: [
          ['From here', 2],
          ['And this', 3],
        ],
      },
    ])
    await settles(boss, id, await draftOf(boss, 'xlsx', bytes), eitherSide('draft'))
    expect(await cellsIn(boss, id, 'Sheet1!A2:B7')).toEqual([
      ['From Excel', 1],
      ['Rent', 10],
      ['From here', 2],
      ['And this', 3],
      ['Rate', 4],
      ['Cloud', 31],
    ])
    expect((await boss.do('fetch', { id, what: 'trace', place: 'Sheet1!B6' }))['sources']).toMatchObject([
      { id: source, state: 'current' },
    ])
    expect((await boss.do('fetch', { id, what: 'comments' }))['comments']).toMatchObject([
      { place: 'Sheet1!B7', text: 'Too much?' },
    ])
  })
  it('F11 asks before a linked number that was typed over in Excel replaces the link', async () => {
    const { boss, acme } = files,
      source = await sheetWith(boss, 'Rates', [['Rate', 4]], acme.shared),
      id = await sheetWith(boss, 'Typed over', [['Rate', 0]], acme.shared),
      look = await boss.read(id)
    good(
      await boss.send('edit', {
        id,
        changeId: boss.changeId(),
        request: idIn(look, 'request'),
        seen: [idIn(look, 'seen')],
        baseRevision: 1,
        edits: [{ edit: 'linkTo', at: 'Sheet1!B1', artifact: source, address: 'Sheet1!B1' }],
      }),
    )
    const bytes = inOffice(await given(boss, id), (text, path) =>
        path.includes('worksheets/') ? text.replace('<v>4</v>', '<v>5</v>') : text,
      ),
      draft = await draftOf(boss, 'xlsx', bytes)
    expect(await merges(boss, id, draft)).toMatchObject({ status: 'needs_review' })
    expect((await clashesIn(boss, id, draft)).map((c) => [c.place, c.choices, c.why.includes('linked')])).toEqual([
      ['Sheet1!B1', ['main', 'draft'], true],
    ])
    await settles(boss, id, draft, eitherSide('main'))
    expect(await cellsIn(boss, id, 'Sheet1!B1')).toEqual([[4]])
    expect((await boss.do('fetch', { id, what: 'trace', place: 'Sheet1!B1' }))['sources']).toMatchObject([
      { id: source },
    ])
  })
  it('F11 takes over a pivot table that was changed in Excel, and asks where two changed the same one', async () => {
    const { boss, acme } = files,
      related = (id: string, kind: string, target: string): string =>
        `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${kind}" Target="${target}"/>`,
      path = 'xl/pivotTables/pivotTable1.xml',
      main = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
    const words = (at: string, text: string): string => `<c r="${at}" t="str"><v>${text}</v></c>`,
      start = madeFile({
        sheets: [
          {
            name: 'Deals',
            rows: `<row r="1">${words('A1', 'Team')}${words('B1', 'Price')}</row><row r="2">${words('A2', 'East')}<c r="B2"><v>5</v></c></row>`,
          },
          {
            name: 'Summary',
            rows: `<row r="3">${words('A3', 'East')}<c r="B3"><v>5</v></c></row>`,
            relations: related('r1', 'pivotTable', '../pivotTables/pivotTable1.xml'),
          },
        ],
        parts: {
          [path]: `<pivotTableDefinition ${main} name="ByTeam" cacheId="3"><location ref="A3:B3" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/></pivotTableDefinition>`,
          [relationsPath(path)]: related('r1', 'pivotCacheDefinition', '../pivotCache/pivotCacheDefinition1.xml'),
          'xl/pivotCache/pivotCacheDefinition1.xml': `<pivotCacheDefinition ${main}><cacheSource type="worksheet"><worksheetSource ref="A1:B2" sheet="Deals"/></cacheSource></pivotCacheDefinition>`,
        },
      })
    const id = idIn(
        await boss.do('create', {
          type: 'spreadsheet',
          title: 'Pivots',
          from: await sent(boss, 'Pivots.xlsx', start),
          in: acme.shared,
        }),
      ),
      gave = await given(boss, id)
    const there = (total: string, shown: number): Uint8Array =>
      savedByExcel(
        rewritten(gave, (text) =>
          text
            .replace('cacheId="3"', `cacheId="9" ${total}="0"`)
            .replace(/(<c r="B3"[^>]*>)<v>5<\/v>/, `$1<v>${shown}</v>`),
        ),
      )
    const [one, two] = [
      await draftOf(boss, 'xlsx', there('rowGrandTotals', 8)),
      await draftOf(boss, 'xlsx', there('colGrandTotals', 9)),
    ]
    expect(await settles(boss, id, one, eitherSide('draft'))).toMatchObject({ status: 'merged' })
    expect([
      await cellsIn(boss, id, 'Summary!B3'),
      partIn(await given(boss, id), path).includes('rowGrandTotals="0"'),
    ]).toEqual([[[8]], true])
    expect(await merges(boss, id, two)).toMatchObject({ status: 'needs_review' })
    await settles(boss, id, two, eitherSide('main'))
    expect([
      await cellsIn(boss, id, 'Summary!B3'),
      partIn(await given(boss, id), path).includes('colGrandTotals="0"'),
    ]).toEqual([[[8]], false])
  })
  it('F11 N20 takes over a result that Excel calculated, knows its own #N/A again, and gives a fixed number its formula back', async () => {
    const { boss, acme } = files,
      rows =
        '<row r="1"><c r="A1"><v>3</v></c><c r="B1"><f>CUBEVALUE("x",A1)</f></c><c r="C1"><f>A1*2</f><v>6</v></c></row>',
      start = madeFile({ sheets: [{ name: 'Plan', rows }] })
    const id = idIn(
        await boss.do('create', {
          type: 'spreadsheet',
          title: 'Cubes',
          from: await sent(boss, 'Cubes.xlsx', start),
          in: acme.shared,
        }),
      ),
      gave = await given(boss, id),
      sheet = 'xl/worksheets/sheet1.xml'
    expect(partIn(gave, sheet)).toContain('#N/A')
    const same = good(await sendBack(boss, 'xlsx', savedByExcel(gave)))
    expect([same['draft'], same['notes']]).toEqual([undefined, [saying('Nothing in this file was changed')]])
    const numbers = await given(boss, id, { numbersOnly: true })
    const typed = inOffice(numbers, (text, path) =>
      path.includes('worksheets/') ? text.replace('<v>3</v>', '<v>4</v>') : text,
    )
    await settles(boss, id, await draftOf(boss, 'xlsx', typed), eitherSide('draft'))
    expect((await boss.read(id, { place: 'Plan!A1:C1' }))['cells']).toMatchObject([
      [{ value: 4 }, { formula: saying('CUBEVALUE') }, { value: 8, formula: '=A1*2' }],
    ])
    const answered = inOffice(await given(boss, id), (text, path) =>
      path === sheet ? text.replace(/(<c r="B1")[^>]*>(<f>[^<]*<\/f>)<v>#N\/A<\/v>/, '$1>$2<v>42</v>') : text,
    )
    await settles(boss, id, await draftOf(boss, 'xlsx', answered), eitherSide('draft'))
    expect((await boss.read(id, { place: 'Plan!B1' }))['cells']).toMatchObject([
      [{ value: 42, formula: saying('CUBEVALUE') }],
    ])
  })
  it('F11 takes the same change that both made for one change', async () => {
    const { boss, mia, acme } = files,
      id = await sheetWith(
        boss,
        'Same',
        [
          ['Rent', 10],
          ['Cloud', 30],
        ],
        acme.shared,
      ),
      bytes = inExcel(await given(boss, id), { edit: 'setCells', at: 'Sheet1!B1', values: [[11], [31]] })
    await mia.edit(id, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[11]] }])
    expect(await merges(boss, id, await draftOf(boss, 'xlsx', bytes))).toMatchObject({ status: 'merged' })
    expect(await cellsIn(boss, id, 'Sheet1!B1:B2')).toEqual([[11], [31]])
    expect(listIn(await boss.read(id), 'cells', Schema.Unknown)).toHaveLength(2)
  })
})
