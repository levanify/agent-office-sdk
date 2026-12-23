import { OpenArtifact, type ArtifactType, type SettleContext, type RawEdit } from '@office/core'
import { expect, it } from 'vitest'
import { trialsOfDecks, trialsOfDocuments, trialsOfSheets, type Trials } from './every-edit.ts'
import { players } from './histories.ts'

const spreadsheet = trialsOfSheets(),
  deck = trialsOfDecks(),
  document = trialsOfDocuments()
function duplicateResult<
  R extends { readonly margin: { readonly links: readonly { readonly id: string }[] } },
  W extends R,
>(
  { type, settle }: { readonly type: ArtifactType<string, R, W>; readonly settle: SettleContext },
  trials: Trials,
  name: string,
  field: string,
  fields: Readonly<Record<string, unknown>> = {},
  alias?: string,
) {
  const trial = trials.all.find(({ edit }) => edit.edit === name)
  if (trial === undefined) throw Error(name)
  const { start, before, edit, context } = trial
  const file = new OpenArtifact(type, trials.starts[start] ?? new Uint8Array())
  expect(file.request(before, context, settle)).not.toHaveProperty('refusal')
  const value = edit[field],
    targets: readonly unknown[] = Array.isArray(value) ? value : [value]
  const selection = field === 'links' ? [file.reader.margin.links[0]?.id] : targets
  const input: RawEdit = { ...edit, ...fields, [field]: fields[field] ?? selection }
  const items = input[field]
  if (!Array.isArray(items) || items.length === 0) throw Error(name)
  const original = file.save()
  const control = new OpenArtifact(type, original)
  expect(control.request([input], context, settle)).not.toHaveProperty('refusal')
  if (alias !== undefined) {
    const alternative = new OpenArtifact(type, original)
    expect(alternative.request([{ ...input, [field]: [alias] }], context, settle)).not.toHaveProperty('refusal')
  }
  const list: readonly unknown[] = items
  const repeated = { ...input, [field]: [...list, alias ?? list[0]] }
  const result = file.request([repeated], context, settle)
  return {
    result: 'refusal' in result ? result.refusal.refused : 'applied',
    unchanged: Buffer.from(file.save()).equals(original),
  }
}
const invalid = { result: 'invalid', unchanged: true }
it('A11 refuses a repeated spreadsheet deleteRows target in rows [cap:CMD-SPREADSHEET-DELETE-ROWS]', () =>
  expect(duplicateResult(players.spreadsheet, spreadsheet, 'deleteRows', 'rows')).toEqual(invalid))
it('A11 refuses a repeated spreadsheet deleteColumns target in columns [cap:CMD-SPREADSHEET-DELETE-COLUMNS]', () =>
  expect(duplicateResult(players.spreadsheet, spreadsheet, 'deleteColumns', 'columns')).toEqual(invalid))
it('A11 refuses a repeated spreadsheet setGroup target in rows [cap:CMD-SPREADSHEET-SET-GROUP]', () =>
  expect(duplicateResult(players.spreadsheet, spreadsheet, 'setGroup', 'rows')).toEqual(invalid))
it('A11 refuses a repeated spreadsheet setHidden target in rows [cap:CMD-SPREADSHEET-SET-HIDDEN]', () =>
  expect(duplicateResult(players.spreadsheet, spreadsheet, 'setHidden', 'rows')).toEqual(invalid))
it('A11 refuses a repeated spreadsheet setSize target in rows [cap:CMD-SPREADSHEET-SET-SIZE]', () =>
  expect(duplicateResult(players.spreadsheet, spreadsheet, 'setSize', 'rows')).toEqual(invalid))
it('A11 refuses a repeated spreadsheet setScenario target in inputs [cap:CMD-SPREADSHEET-SET-SCENARIO]', () =>
  expect(duplicateResult(players.spreadsheet, spreadsheet, 'setScenario', 'inputs')).toEqual(invalid))
it('A11 refuses a repeated spreadsheet setPageSetup target in printArea [cap:CMD-SPREADSHEET-SET-PAGE-SETUP]', () =>
  expect(duplicateResult(players.spreadsheet, spreadsheet, 'setPageSetup', 'printArea', {}, 'revenue!A1:C12')).toEqual(
    invalid,
  ))
it('A11 refuses a repeated spreadsheet setPageSetup target in breaksBeforeRows [cap:CMD-SPREADSHEET-SET-PAGE-SETUP]', () =>
  expect(
    duplicateResult(players.spreadsheet, spreadsheet, 'setPageSetup', 'breaksBeforeRows', {
      breaksBeforeRows: ['Revenue!5:5'],
    }),
  ).toEqual(invalid))
it('A11 refuses a repeated spreadsheet setPageSetup target in breaksBeforeColumns [cap:CMD-SPREADSHEET-SET-PAGE-SETUP]', () =>
  expect(
    duplicateResult(players.spreadsheet, spreadsheet, 'setPageSetup', 'breaksBeforeColumns', {
      breaksBeforeColumns: ['Revenue!D:D'],
    }),
  ).toEqual(invalid))
it('A11 refuses a repeated spreadsheet protectSheet target in editable [cap:CMD-SPREADSHEET-PROTECT-SHEET] [cap:SH-70] [cap:SH-71]', () =>
  expect(
    duplicateResult(
      players.spreadsheet,
      spreadsheet,
      'protectSheet',
      'editable',
      { editable: ['Revenue!A3'] },
      'Revenue!A3:A3',
    ),
  ).toEqual(invalid))
it('A11 refuses a repeated spreadsheet deleteShapes target in shapes [cap:CMD-SPREADSHEET-DELETE-SHAPES]', () =>
  expect(duplicateResult(players.spreadsheet, spreadsheet, 'deleteShapes', 'shapes', {}, 'Revenue!regions')).toEqual(
    invalid,
  ))
it('A11 refuses a repeated spreadsheet replaceText search scope [cap:CMD-SPREADSHEET-REPLACE-TEXT] [cap:SH-09]', () =>
  expect(
    duplicateResult(
      players.spreadsheet,
      spreadsheet,
      'replaceText',
      'in',
      { in: ['Revenue'], find: 'cost', replacement: 'spend' },
      'revenue',
    ),
  ).toEqual(invalid))
it('A11 refuses a repeated spreadsheet updateLinks target in links [cap:CMD-SPREADSHEET-UPDATE-LINKS]', () =>
  expect(duplicateResult(players.spreadsheet, spreadsheet, 'updateLinks', 'links')).toEqual(invalid))
it('A11 refuses a repeated spreadsheet confirmResults target in reviewed [cap:CMD-SPREADSHEET-CONFIRM-RESULTS]', () =>
  expect(
    duplicateResult(players.spreadsheet, spreadsheet, 'confirmResults', 'reviewed', {
      range: undefined,
      reviewed: [{ place: 'Model!A8', value: 21 }],
    }),
  ).toEqual(invalid))
it('A11 refuses a repeated deck deleteTableRows target in rows [cap:CMD-DECK-DELETE-TABLE-ROWS]', () =>
  expect(duplicateResult(players.deck, deck, 'deleteTableRows', 'rows')).toEqual(invalid))
it('A11 refuses a repeated deck deleteTableColumns target in columns [cap:CMD-DECK-DELETE-TABLE-COLUMNS]', () =>
  expect(duplicateResult(players.deck, deck, 'deleteTableColumns', 'columns')).toEqual(invalid))
it('A11 refuses a repeated deck arrangeShapes target in shapes [cap:CMD-DECK-ARRANGE-SHAPES]', () =>
  expect(
    duplicateResult(players.deck, deck, 'arrangeShapes', 'shapes', { shapes: ['Slide 3/Title 1'], order: 'front' }),
  ).toEqual(invalid))
it('A11 refuses a repeated deck copyShapes target in shapes [cap:CMD-DECK-COPY-SHAPES]', () =>
  expect(duplicateResult(players.deck, deck, 'copyShapes', 'shapes')).toEqual(invalid))
it('A11 refuses a repeated deck deleteShapes target in shapes [cap:CMD-DECK-DELETE-SHAPES]', () =>
  expect(duplicateResult(players.deck, deck, 'deleteShapes', 'shapes')).toEqual(invalid))
it('A11 refuses a repeated deck groupShapes target in shapes [cap:CMD-DECK-GROUP-SHAPES]', () =>
  expect(duplicateResult(players.deck, deck, 'groupShapes', 'shapes')).toEqual(invalid))
it('A11 refuses a repeated deck setPosition target in shapes [cap:CMD-DECK-SET-POSITION]', () =>
  expect(duplicateResult(players.deck, deck, 'setPosition', 'shapes')).toEqual(invalid))
it('A11 refuses a repeated deck setShapeStyle target in shapes [cap:CMD-DECK-SET-SHAPE-STYLE]', () =>
  expect(duplicateResult(players.deck, deck, 'setShapeStyle', 'shapes')).toEqual(invalid))
it('A11 refuses a repeated deck deleteSlides target in slides [cap:CMD-DECK-DELETE-SLIDES]', () =>
  expect(duplicateResult(players.deck, deck, 'deleteSlides', 'slides')).toEqual(invalid))
it('A11 refuses a repeated deck moveSlides target in slides [cap:CMD-DECK-MOVE-SLIDES]', () =>
  expect(duplicateResult(players.deck, deck, 'moveSlides', 'slides')).toEqual(invalid))
it('A11 refuses a repeated deck setBackground target in slides [cap:CMD-DECK-SET-BACKGROUND]', () =>
  expect(duplicateResult(players.deck, deck, 'setBackground', 'slides')).toEqual(invalid))
it('A11 refuses a repeated deck setFooter target in slides [cap:CMD-DECK-SET-FOOTER]', () =>
  expect(duplicateResult(players.deck, deck, 'setFooter', 'slides', { slides: ['Slide 2'] })).toEqual(invalid))
it('A11 refuses a repeated deck replaceText search scope [cap:CMD-DECK-REPLACE-TEXT]', () =>
  expect(duplicateResult(players.deck, deck, 'replaceText', 'in', { in: ['Slide 1'] })).toEqual(invalid))
it('A11 refuses a repeated deck updateLinks target in links [cap:CMD-DECK-UPDATE-LINKS]', () =>
  expect(duplicateResult(players.deck, deck, 'updateLinks', 'links')).toEqual(invalid))
it('A11 refuses a repeated document deleteTableRows target in rows [cap:CMD-DOCUMENT-DELETE-TABLE-ROWS]', () =>
  expect(duplicateResult(players.document, document, 'deleteTableRows', 'rows')).toEqual(invalid))
it('A11 refuses a repeated document deleteTableColumns target in columns [cap:CMD-DOCUMENT-DELETE-TABLE-COLUMNS]', () =>
  expect(duplicateResult(players.document, document, 'deleteTableColumns', 'columns')).toEqual(invalid))
it('A11 refuses a repeated document deleteBlocks target in blocks [cap:CMD-DOCUMENT-DELETE-BLOCKS]', () =>
  expect(duplicateResult(players.document, document, 'deleteBlocks', 'blocks')).toEqual(invalid))
it('A11 refuses a repeated document moveBlocks target in blocks [cap:CMD-DOCUMENT-MOVE-BLOCKS]', () =>
  expect(duplicateResult(players.document, document, 'moveBlocks', 'blocks')).toEqual(invalid))
it('A11 refuses a repeated document setPosition target in shapes [cap:CMD-DOCUMENT-SET-POSITION]', () =>
  expect(duplicateResult(players.document, document, 'setPosition', 'shapes')).toEqual(invalid))
it('A11 refuses a repeated document setList target in paragraphs [cap:CMD-DOCUMENT-SET-LIST] [cap:DO-12] [cap:DO-13]', () =>
  expect(duplicateResult(players.document, document, 'setList', 'paragraphs', {}, 'k_s00001')).toEqual(invalid))
it('A11 refuses a repeated document setParagraphStyle target in at [cap:CMD-DOCUMENT-SET-PARAGRAPH-STYLE]', () =>
  expect(duplicateResult(players.document, document, 'setParagraphStyle', 'at', {}, 'k_s00001')).toEqual(invalid))
it('A11 refuses a repeated document setBibliographySource target in citeAt [cap:CMD-DOCUMENT-SET-BIBLIOGRAPHY-SOURCE]', () =>
  expect(duplicateResult(players.document, document, 'setBibliographySource', 'citeAt', {}, 'k_s00001')).toEqual(
    invalid,
  ))
it('A11 refuses a repeated document replaceText search scope [cap:CMD-DOCUMENT-REPLACE-TEXT] [cap:DO-06]', () =>
  expect(duplicateResult(players.document, document, 'replaceText', 'in', { in: ['paragraph 1'] }, 'k_s00001')).toEqual(
    invalid,
  ))
it('A11 refuses a repeated document reviewChanges target in changes [cap:CMD-DOCUMENT-REVIEW-CHANGES]', () =>
  expect(duplicateResult(players.document, document, 'reviewChanges', 'changes', { changes: ['change 1'] })).toEqual(
    invalid,
  ))
it('A11 refuses a repeated document updateLinks target in links [cap:CMD-DOCUMENT-UPDATE-LINKS]', () =>
  expect(duplicateResult(players.document, document, 'updateLinks', 'links')).toEqual(invalid))
