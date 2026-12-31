import { issuesIn, readAs } from '@office/core'
import { expect, it } from 'vitest'
import { Result } from 'effect'
import type { RawEdit } from '@office/core'
import { doc } from '../public.ts'
import * as raw from './raw-edits.ts'

const at = 'paragraph 1',
  table = 'table 1',
  picture = 'picture 1',
  section = 'section 1',
  where = { after: at },
  part = { from: 0, to: 3 }
const sent: Readonly<Record<keyof typeof raw, RawEdit>> = {
  changeDrawing: raw.changeDrawing(picture, { kind: 'text', text: 'Updated label' }),
  rename: raw.rename('Notes'),
  equation: raw.equation(at, 'a^{2}', { offset: 0, mathStyle: 'inline' }),
  setText: raw.setText(at, 'plums', part),
  setTextStyle: raw.setTextStyle(at, { bold: true }, part),
  setParagraphStyle: raw.setParagraphStyle([at], { named: 'Normal', style: { align: 'centre' } }),
  replaceText: raw.replaceText('a', 'b', { in: [at], matchCase: true, wholeWords: true }),
  setHyperlink: raw.setHyperlink(at, 'https://example.com', part),
  splitParagraph: raw.splitParagraph(at, 2),
  joinParagraphs: raw.joinParagraphs(at, 'paragraph 2'),
  insertBlocks: raw.insertBlocks(where, [{ paragraph: 'plums' }, { table: { content: [['a']], headingRows: 1 } }]),
  deleteBlocks: raw.deleteBlocks([at]),
  moveBlocks: raw.moveBlocks([at], 'end'),
  setList: raw.setList([at], { list: 'bullet', level: 1 }),
  setNamedStyle: raw.setNamedStyle('Big', { basedOn: 'Normal' }),
  addLiveTable: raw.addLiveTable(where, { artifact: 'a_1', range: 'Sheet1!D4:E5', sourceRevision: 1 }),
  addTable: raw.addTable(where, [['a', 'b']]),
  setTableCells: raw.setTableCells(table, 'A1', { content: [['a']] }),
  insertTableRows: raw.insertTableRows(table, 1),
  insertTableColumns: raw.insertTableColumns(table, 1),
  deleteTableRows: raw.deleteTableRows(table, [1]),
  deleteTableColumns: raw.deleteTableColumns(table, [1]),
  mergeTableCells: raw.mergeTableCells(table, 'A1:B1', true),
  setTableLayout: raw.setTableLayout(table, { headingRows: 1, align: 'left' }),
  addPicture: raw.addPicture(where, { upload: 'up_1', description: 'A flag' }),
  replacePicture: raw.replacePicture(picture, 'up_1'),
  addChart: raw.addChart(where, 'column', { labels: ['a'], series: [{ name: 'b', values: [1] }] }, ''),
  chartFromCells: raw.chartFromCells('chart 1', 'art_1', 'Model!A1:C4', 'rows'),
  copyChart: raw.copyChart('chart 1', where),
  cropPicture: raw.cropPicture(picture, { left: 0.1 }),
  setPosition: raw.setPosition([picture], { width: 100 }),
  changeDiagram: raw.changeDiagram(picture, { action: 'move', id: 5, parent: 2, index: 0 }),
  insertBreak: raw.insertBreak(where, 'page'),
  setSection: raw.setSection(section, { columns: 2 }),
  setHeaderFooter: raw.setHeaderFooter(section, 'header', 'all', [{ paragraph: 'Draft' }]),
  setPageNumbers: raw.setPageNumbers(section, { start: 1 }),
  addFootnote: raw.addFootnote(at, 2, 'a note'),
  form: raw.form([{ at: 'k_1', binding: 'review' }]),
  control: raw.control(
    at,
    'new',
    [
      { value: 'new', label: 'New' },
      { value: 'done', label: 'Done' },
    ],
    true,
  ),
  bookmark: raw.bookmark('Sales', { at, part: { from: 0, to: 2 } }),
  endnote: raw.endnote(at, 'a note', 2),
  setFootnote: raw.setFootnote('footnote 1', 'a note'),
  buildingBlock: raw.buildingBlock({ library: 'Greeting', where: { after: at }, parameters: { client: 'Ada' } }),
  populate: raw.populate({ values: { client: 'Ada', total: 12.5, note: null } }),
  updateWordFields: raw.updateWordFields({ at, insertDate: 'yyyy-MM-dd' }),
  setSubjectIndex: raw.setSubjectIndex({ at, levels: ['Sales'] }),
  setBibliographySource: raw.setBibliographySource({
    key: 'report',
    author: 'K. Lee',
    title: 'Results',
    year: 2026,
    citeAt: [at],
  }),
  addCaption: raw.addCaption(table, 'Sales', 'Table', 'above'),
  addReference: raw.addReference(at, 2, 'paragraph 2', 'text'),
  insertContents: raw.insertContents('start', 1, 3, 'Contents'),
  updateContents: raw.updateContents(),
  reviewChanges: raw.reviewChanges('all', true),
  linkTo: raw.linkTo(at, 'art_1', 'Model!C4', part),
  updateLinks: raw.updateLinks('all'),
  removeLink: raw.removeLink('k_1'),
  addComment: raw.addComment(at, 'Why?'),
  replyToComment: raw.replyToComment('k_1', 'So'),
  editComment: raw.editComment('k_1', 'How?'),
  resolveComment: raw.resolveComment('k_1', false),
  deleteComment: raw.deleteComment('k_1'),
  citeSource: raw.citeSource(at, { web: 'https://example.com' }),
  removeSource: raw.removeSource('k_1'),
}
it('W01 the editor sends every edit in the form that the document type reads', () => {
  const wrong = Object.values(sent).flatMap(({ edit, ...fields }) => {
    const known = doc.edits.find((e) => e.name === edit),
      read = known === undefined ? undefined : readAs(known.input, fields)
    return read !== undefined && Result.isSuccess(read)
      ? []
      : [
          `${edit}: ${
            (read &&
              issuesIn(read.failure)
                .map((i) => `${i.path.join('.')} ${i.message}`)
                .join(', ')) ??
            'not known'
          }`,
        ]
  })
  expect(wrong).toEqual([])
})
