import { OpenArtifact, Recorded, type RawEdit, type Context, type ArtifactType, type SettleContext } from '@office/core'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { trialsOfDecks, trialsOfDocuments, trialsOfSheets, type Trials } from './every-edit.ts'
import { filled, reopened, TryDeck } from '../decks/try-deck.ts'
import { players } from './histories.ts'

type Kind = keyof typeof players
type Fields = Readonly<Record<string, readonly string[]>>
const shared = {
  chart: [
    'setChartData',
    'addSeries',
    'removeSeries',
    'moveSeries',
    'setSeries',
    'setAxis',
    'setChartText',
    'setChartStyle',
    'copyChart',
    'setFinanceParts',
  ],
  comment: ['replyToComment', 'editComment', 'resolveComment', 'deleteComment'],
  links: ['updateLinks'],
  in: ['replaceText'],
}
const selections: Readonly<Record<Kind, Fields>> = {
  spreadsheet: {
    ...shared,
    at: [
      'setCells',
      'setHyperlink',
      'addShape',
      'addPicture',
      'setTextStyle',
      'setPivot',
      'linkTo',
      'removeLink',
      'citeSource',
      'removeSource',
      'addComment',
    ],
    before: ['insertRows', 'insertColumns'],
    cell: ['setNote'],
    columns: ['deleteColumns'],
    from: ['copyCells', 'moveCells'],
    name: ['deleteName'],
    on: ['addChart'],
    position: ['addSheet'],
    range: [
      'rangePolicy',
      'splitText',
      'fillCells',
      'clearCells',
      'insertCells',
      'deleteCells',
      'mergeCells',
      'setReferences',
      'moveAxes',
      'setStyle',
      'setTable',
      'sort',
      'setFilter',
      'setConditionalFormats',
      'setInputRule',
      'setArrayFormula',
      'setSensitivityTable',
      'confirmResults',
    ],
    result: ['goalSeek'],
    rows: ['deleteRows', 'setSize', 'setHidden', 'setGroup'],
    shape: ['placeOnSheet'],
    shapes: ['deleteShapes'],
    sheet: [
      'setScenario',
      'setPageSetup',
      'protectSheet',
      'renameSheet',
      'moveSheet',
      'copySheet',
      'deleteSheet',
      'setSheetView',
      'setName',
    ],
    table: ['removeTable'],
    target: ['setSparkline'],
    workbook: ['setOutsideLinks'],
    whole: ['rename', 'setCalculation', 'recalculate', 'protectWorkbook'],
  },
  document: {
    ...shared,
    at: [
      'setText',
      'setTextStyle',
      'setParagraphStyle',
      'setHyperlink',
      'splitParagraph',
      'addFootnote',
      'addCaption',
      'addReference',
      'linkTo',
      'removeLink',
      'addComment',
      'citeSource',
      'removeSource',
    ],
    basedOn: ['setNamedStyle'],
    blocks: ['deleteBlocks', 'moveBlocks'],
    changes: ['reviewChanges'],
    citeAt: ['setBibliographySource'],
    contents: ['updateContents'],
    first: ['joinParagraphs'],
    footnote: ['setFootnote'],
    paragraphs: ['setList'],
    picture: ['replacePicture', 'cropPicture'],
    section: ['setSection', 'setPageNumbers', 'setHeaderFooter'],
    shapes: ['setPosition'],
    table: [
      'insertTableRows',
      'deleteTableRows',
      'insertTableColumns',
      'deleteTableColumns',
      'mergeTableCells',
      'setTableLayout',
      'setTableCells',
    ],
    where: ['addPicture', 'insertBreak', 'insertContents', 'insertBlocks', 'addTable', 'addChart'],
    whole: ['rename'],
  },
  deck: {
    ...shared,
    at: [
      'addPicture',
      'setHyperlink',
      'setParagraphStyle',
      'setTextStyle',
      'setText',
      'linkTo',
      'addComment',
      'citeSource',
      'removeSource',
      'removeLink',
    ],
    on: ['addChart'],
    picture: ['cropPicture', 'replacePicture'],
    shapes: ['arrangeShapes', 'copyShapes', 'deleteShapes', 'groupShapes', 'setPosition', 'setShapeStyle'],
    slide: [
      'addShape',
      'duplicateSlide',
      'addMekko',
      'setNotes',
      'setSlide',
      'setDesignLayout',
      'setDiagram',
      'setShapePath',
      'setModelView',
      'addTable',
    ],
    scope: ['setTheme'],
    slides: ['deleteSlides', 'moveSlides', 'setBackground', 'setFooter', 'setSection'],
    table: [
      'deleteTableColumns',
      'deleteTableRows',
      'insertTableColumns',
      'insertTableRows',
      'mergeTableCells',
      'setTableCells',
      'setTableLayout',
    ],
    where: ['addSlide'],
    whole: ['rename', 'setPrintMaster', 'setSlideSize'],
  },
}
function author(context: Context, prefix = 'editor'): Context {
  let count = 0
  return {
    ...context,
    author: prefix === 'peer' ? 'u_peer' : context.author,
    ids: { next: () => prefix + String(++count) },
  }
}
function prepare(kind: Kind, edit: RawEdit, link: string | undefined): RawEdit {
  if (edit.edit === 'updateLinks') return { ...edit, links: [link] }
  if (kind === 'document') {
    if (edit.edit === 'replaceText') return { ...edit, in: ['paragraph 1'] }
    if (edit.edit === 'reviewChanges') return { ...edit, changes: ['change 1'] }
    if (edit.edit === 'updateContents') return { ...edit, contents: 'contents 1' }
    if (edit['section'] !== undefined) return { ...edit, section: 'paragraph 1' }
    if (edit.edit === 'moveBlocks') return edit
    if (edit['where'] === 'end' || edit['where'] === 'start') return { ...edit, where: { after: 'paragraph 1' } }
    if (edit.edit === 'setNamedStyle') return { ...edit, name: 'Callout', basedOn: 'Brand' }
  }
  if (kind === 'deck' && edit.edit === 'replaceText') return { ...edit, in: ['Slide 1'] }
  if (kind === 'spreadsheet' && edit.edit === 'addSheet') return { ...edit, position: 3 }
  if (kind === 'spreadsheet' && edit.edit === 'setName') return { ...edit, sheet: 'Revenue' }
  return edit
}
const command = z.looseObject({ edit: z.string() })
function shift(kind: Kind, edit: RawEdit): { readonly insert: readonly RawEdit[]; readonly after: RawEdit } {
  const name = edit.edit
  if (kind === 'document')
    return {
      insert: [{ edit: 'insertBlocks', where: 'start', blocks: [{ paragraph: 'Inserted by another author' }] }],
      after: command.parse(JSON.parse(JSON.stringify(edit).replaceAll('"paragraph 1"', '"paragraph 2"'))),
    }
  if (kind === 'deck') {
    const insert: RawEdit[] = [{ edit: 'addSlide', layout: 'Blank', where: 'start' }]
    const slide = JSON.stringify(edit).match(/Slide (\d+)\//)?.[1]
    if (slide !== undefined) {
      const at = 'Slide ' + String(Number(slide) + 1)
      insert.push(
        {
          edit: 'addShape',
          slide: at,
          kind: 'rect',
          name: 'Prefix',
          position: { x: 10, y: 10, width: 20, height: 20 },
        },
        { edit: 'arrangeShapes', shapes: [at + '/Prefix'], order: 'back' },
      )
    }
    return {
      insert,
      after: command.parse(
        JSON.parse(JSON.stringify(edit).replace(/Slide (\d+)/g, (_, n: string) => 'Slide ' + String(Number(n) + 1))),
      ),
    }
  }
  if (
    ['protectSheet', 'addSheet', 'renameSheet', 'moveSheet', 'copySheet', 'deleteSheet', 'setSheetView'].includes(name)
  )
    return {
      insert: [{ edit: 'addSheet', position: 1, name: 'Prefix' }],
      after: name === 'addSheet' ? { ...edit, position: 4 } : edit,
    }
  if (name === 'insertColumns' || name === 'deleteColumns')
    return {
      insert: [{ edit: 'insertColumns', before: 'Revenue!A', count: 1 }],
      after: name === 'insertColumns' ? { ...edit, before: 'Revenue!D' } : { ...edit, columns: 'Revenue!E:E' },
    }
  const sheet = ['setScenario', 'setSensitivityTable', 'goalSeek', 'setOutsideLinks', 'confirmResults'].includes(name)
    ? 'Model'
    : ['removeTable', 'sort', 'setFilter', 'replaceText', 'copyChart'].includes(name)
      ? 'Deals'
      : 'Revenue'
  let after: RawEdit = command.parse(
    JSON.parse(
      JSON.stringify(edit).replace(
        /(Revenue|Deals|Model)!([A-Z]*)(\d+)(:[A-Z]*\d+)?/g,
        (full, s: string, c: string, r: string, end: string | undefined) =>
          s === sheet
            ? s + '!' + c + String(Number(r) + 1) + (end?.replace(/\d+$/, (n) => String(Number(n) + 1)) ?? '')
            : full,
      ),
    ),
  )
  if (name === 'setCells')
    after = {
      ...after,
      values: [
        [120, '=B4*2'],
        ['text', null],
      ],
    }
  if (name === 'setSensitivityTable') after = { ...after, rowInput: 'B3', columnInput: 'B2' }
  return { insert: [{ edit: 'insertRows', before: sheet + '!1', count: 1 }], after }
}
function missing(kind: Kind, edit: RawEdit, field: string): RawEdit {
  const absent = kind === 'document' ? 'k_absent' : kind === 'deck' ? 'p_absent' : 'Absent!A1'
  const selection: Readonly<Record<string, unknown>> = {
    where: { after: absent },
    scope: { slide: absent },
    basedOn: 'Absent',
    name: 'Absent',
    comment: 'm_absent',
    links: ['l_absent'],
    sheet: 'Absent',
    workbook: 'Absent.xlsx',
    position: 999,
    changes: ['change 999'],
  }
  return { ...edit, [field]: selection[field] ?? (Array.isArray(edit[field]) ? [absent] : absent) }
}
function run<R extends { readonly margin: { readonly links: readonly { readonly id: string }[] } }, W extends R>(
  kind: Kind,
  { type, settle }: { readonly type: ArtifactType<string, R, W>; readonly settle: SettleContext },
  { all, starts }: Trials,
  mode: 'insert' | 'reject',
) {
  const names = type.edits.map((e) => e.name)
  const selected = Object.entries(selections[kind]).flatMap(([field, edits]) => edits.map((name) => ({ field, name })))
  expect(selected.map(({ name }) => name).sort()).toEqual(names.sort())
  let count = 0
  for (const { field, name } of selected) {
    if (field === 'whole') continue
    const trial = all.find(
      ({ edit }) =>
        edit.edit === name &&
        !(
          (name === 'setFooter' && edit['slides'] === undefined) ||
          (name === 'addSlide' && edit['where'] === 'start') ||
          (kind === 'spreadsheet' && name === 'replaceText' && edit['formulas'] !== 'change')
        ),
    )
    if (trial === undefined) throw Error(name)
    const { start, context, before, edit: original } = trial
    const source = new OpenArtifact(type, starts[start] ?? new Uint8Array())
    const setup =
      name === 'setNamedStyle'
        ? [{ edit: name, name: 'Brand', text: { size: 14 } }]
        : name === 'setSlide'
          ? [{ edit: name, slide: 'Slide 1', section: 'Introduction' }]
          : before
    expect(source.request(setup, context, settle), name).not.toHaveProperty('refusal')
    const edit = prepare(kind, original, source.reader.margin.links[0]?.id)
    const snapshot = source.save()
    const copy = new OpenArtifact(type, snapshot)
    if (mode === 'reject') {
      const valid =
        kind === 'document' && name !== 'reviewChanges'
          ? command.parse(JSON.parse(JSON.stringify(edit).replaceAll('"paragraph 1"', '"k_s00001"')))
          : edit
      expect(source.request([valid], author(context), settle, trial.guard), name).not.toHaveProperty('refusal')
      const elsewhere = new OpenArtifact(type, type.empty('Elsewhere'))
      for (const [target, attempt] of [
        [copy, missing(kind, valid, field)],
        [elsewhere, valid],
      ] as const) {
        const was = target.save()
        expect(
          type
            .listed(name)
            ?.input.safeParse(Object.fromEntries(Object.entries(attempt).filter(([key]) => key !== 'edit'))).success,
          name,
        ).toBe(true)
        const result = target.request([attempt], author(context), settle, trial.guard)
        expect('refusal' in result, name + ' ' + JSON.stringify(attempt)).toBe(true)
        expect(target.save(), name).toEqual(was)
      }
    } else {
      const planned = source.request([edit], author(context), settle, trial.guard)
      if ('refusal' in planned) throw Error(name + ': ' + planned.refusal.message)
      const { insert, after } = shift(kind, edit)
      const peer = author(context, 'peer')
      for (const item of insert) expect(copy.request([item], peer, settle), name).not.toHaveProperty('refusal')
      const shifted = copy.save()
      const ref = new OpenArtifact(type, shifted)
      expect(ref.request([after], author(context), settle, trial.guard), name).not.toHaveProperty('refusal')
      const arrived = copy.accept(Recorded.parse(JSON.parse(JSON.stringify(planned))).edits, settle, trial.guard)
      expect(arrived, name).not.toHaveProperty('refusal')
      expect(Buffer.from(copy.save()).equals(ref.save()), name).toBe(true)
    }
    count++
  }
  return count
}
it(
  'A04 follows every addressed spreadsheet command after insertion [cap:ACTION-EDIT]',
  () => expect(run('spreadsheet', players.spreadsheet, trialsOfSheets(), 'insert')).toBe(73),
  30000,
)
it(
  'A11 refuses missing and foreign spreadsheet targets without mutation [cap:ACTION-EDIT]',
  () => expect(run('spreadsheet', players.spreadsheet, trialsOfSheets(), 'reject')).toBe(73),
  30000,
)
it(
  'A04 follows every addressed deck command after insertion [cap:ACTION-EDIT]',
  () => expect(run('deck', players.deck, trialsOfDecks(), 'insert')).toBe(59),
  30000,
)
it(
  'A11 refuses missing and foreign deck targets without mutation [cap:ACTION-EDIT]',
  () => expect(run('deck', players.deck, trialsOfDecks(), 'reject')).toBe(59),
  30000,
)
it(
  'A04 follows every addressed document command after insertion [cap:ACTION-EDIT]',
  () => expect(run('document', players.document, trialsOfDocuments(), 'insert')).toBe(57),
  30000,
)
it(
  'A11 refuses missing and foreign document targets without mutation [cap:ACTION-EDIT]',
  () => expect(run('document', players.document, trialsOfDocuments(), 'reject')).toBe(57),
  30000,
)
it('A04 keeps the first section boundary on the original slide through PPTX after a peer insertion [cap:CMD-DECK-SET-SLIDE]', () => {
  const source = filled()
  const copy = new TryDeck(source.save(), { names: 'peer' })
  const section = source.does({ edit: 'setSlide', slide: 'Slide 2', section: 'Appendix' })
  expect(
    copy.shared.request(
      [{ edit: 'addSlide', layout: 'Blank', where: 'start' }],
      author(copy.context(), 'peer'),
      players.deck.settle,
    ),
  ).not.toHaveProperty('refusal')
  expect(copy.shared.accept(section.edits, players.deck.settle)).not.toHaveProperty('refusal')
  const saved = reopened(copy.deck)
  const appendix = saved.sections.find((entry) => entry.name === 'Appendix')
  if (appendix === undefined) throw Error('Lost section')
  expect(saved.slides.map((slide) => slide.section === appendix.id)).toEqual([false, false, true, true])
})
