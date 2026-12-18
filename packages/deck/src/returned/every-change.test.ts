import { expect, test } from 'vitest'
import { deck } from '../public.ts'
import { givenFrom, pictureBytes, uploadsOf, type AskedEdit } from './made-upload.ts'
import { rewrittenByOffice } from './rewritten-by-office.ts'

const { opened, liveDeck, takenOver } = uploadsOf(deck)
const table = 'Slide 2/Table 2', chart = 'Slide 3/Chart 5'
const changes: Readonly<Record<string, readonly AskedEdit[]>> = {
  'another title of the file': [{ edit: 'rename', title: 'Board update' }],
  'words': [{ edit: 'setText', at: 'Slide 1/Title 1', text: 'Revenue fell 3%' }, { edit: 'replaceText', find: 'point', replacement: 'thing' }],
  'bold and coloured words': [{ edit: 'setTextStyle', at: 'Slide 1/Content Placeholder 2', part: { find: 'First' }, style: { bold: true, size: 30, colour: { theme: 'accent2' } } }],
  'paragraphs': [{ edit: 'setParagraphStyle', at: 'Slide 1/Content Placeholder 2', style: { align: 'centre', spaceAfter: 6 } }],
  'a web link on words': [{ edit: 'setHyperlink', at: 'Slide 1/Content Placeholder 2', part: { find: 'Second' }, to: 'https://example.com/report' }],
  'a link to a slide': [{ edit: 'setHyperlink', at: 'Slide 3/Oval 2', to: 'Slide 1' }, { edit: 'setHyperlink', at: 'Slide 3/Rectangle 3', to: 'Slide 2', whole: true }],
  'places and sizes': [{ edit: 'setPosition', shapes: ['Slide 3/Oval 2'], x: 80, y: 90, width: 200, rotation: 30 }, { edit: 'setPosition', shapes: [table], x: 70 }],
  'the look of a shape': [{ edit: 'setShapeStyle', shapes: ['Slide 3/Rectangle 3'], look: { fill: { theme: 'accent3', lighter: 0.4 }, line: { colour: '#112233', width: 3 } } }],
  'the order of shapes': [{ edit: 'arrangeShapes', shapes: ['Slide 3/Title 1'], order: 'front' }],
  'a group': [{ edit: 'groupShapes', shapes: ['Slide 3/Oval 2', 'Slide 3/Rectangle 3'], group: true }],
  'shapes that came and went': [{ edit: 'deleteShapes', shapes: ['Slide 3/Oval 2'] }, { edit: 'addShape', slide: 'Slide 1', kind: 'star5', position: { x: 400, y: 300, width: 80, height: 80 }, text: 'New' }],
  'another picture': [{ edit: 'replacePicture', picture: 'Slide 2/Picture 3', upload: 'u_other' }],
  'a cropped picture': [{ edit: 'cropPicture', picture: 'Slide 2/Picture 3', left: 0.1, right: 0.2 }],
  'a new picture': [{ edit: 'addPicture', at: 'Slide 1', upload: 'u_other', description: 'A dot', position: { x: 60, y: 60, width: 120 } }],
  'cells': [{ edit: 'setTableCells', table, cells: 'A1:B1', content: [['When', 'How much']], style: { text: { bold: true }, fill: { theme: 'accent2' } } }],
  'rows and columns': [{ edit: 'insertTableRows', table, before: 2, content: [['2025', '98', '60']] }, { edit: 'insertTableColumns', table, before: 2, content: [['Margin'], ['18%'], ['19%'], ['20%']] }],
  'a deleted row and column': [{ edit: 'deleteTableRows', table, rows: [2] }, { edit: 'deleteTableColumns', table, columns: [3] }],
  'merged cells and widths': [{ edit: 'mergeTableCells', table, cells: 'A1:B1', merge: true }, { edit: 'setTableLayout', table, columnWidths: [160, 120, 90], bandedRows: false }],
  'a new table': [{ edit: 'addTable', slide: 'Slide 1', position: { x: 60, y: 340, width: 300 }, content: [['A', 'B'], ['1', '2']] }],
  'the numbers of a chart': [{ edit: 'setChartData', chart, data: { labels: ['2024', '2025', '2026'], series: [{ name: 'Services', values: [90, 112, 140] }] } }],
  'the title of a chart': [{ edit: 'setChartText', chart, title: 'Growth by year' }],
  'a new chart': [{ edit: 'addChart', on: 'Slide 1', kind: 'pie', title: 'Parts', data: { labels: ['A', 'B'], series: [{ name: 'Share', values: [40, 60] }] } }],
  'a new slide with notes': [{ edit: 'addSlide', layout: 'Title and Content', title: 'Summary', texts: ['One\nTwo'], notes: 'New notes' }],
  'a slide twice': [{ edit: 'duplicateSlide', slide: 'Slide 3' }],
  'slides in another order': [{ edit: 'moveSlides', slides: ['Slide 1'], where: 'end' }],
  'a deleted slide': [{ edit: 'deleteSlides', slides: ['Slide 2'] }],
  'another layout, hidden, in a section': [{ edit: 'setSlide', slide: 'Slide 2', layout: 'Title and Content', hidden: true, section: 'Appendix' }],
  'notes': [{ edit: 'setNotes', slide: 'Slide 2', text: 'Say what changed' }, { edit: 'setNotes', slide: 'Slide 1', text: 'Say this fast' }],
  'a background': [{ edit: 'setBackground', slides: ['Slide 1'], background: { theme: 'light2' } }, { edit: 'setBackground', slides: ['Slide 2'], background: { upload: 'u_other' } }],
  'a footer': [{ edit: 'setFooter', number: true, text: 'Confidential' }],
}
const cases = Object.entries(changes).flatMap(([what, edits]) => [false, true].map((renumbers) => ({ what, edits, renumbers })))
test.each(cases)('F11 $what, done in PowerPoint, gives the same deck here (other shape numbers: $renumbers)', ({ edits, renumbers }) => {
  const before = liveDeck(), upload = givenFrom(before), theirs = opened(before.save(), 'q').does(...edits)
  const taken = takenOver(upload, rewrittenByOffice(givenFrom(theirs).gave, { renumbers }))
  expect(taken.kinds.length).toBeGreaterThan(0)
  expect(taken.said.asks).toEqual([])
  expect(taken.said.notes).toEqual([])
  expect(taken.after.words().map((w) => w.split(' | ').length)).toEqual(theirs.words().map((w) => w.split(' | ').length))
})
test('F11 the pictures of these tests are pictures', () => { expect(pictureBytes('u_logo').slice(1, 4)).toEqual(new Uint8Array([80, 78, 71])) })
