import type { DeckEdit } from '@office/deck'
import { deck, type Specimen } from '../specimen.ts'

const place = (x: number, y: number, width: number, height: number) => ({
  x,
  y,
  width,
  height,
  rotation: 0,
  flipH: false,
  flipV: false,
})
const slide = (title: string): DeckEdit => ({ edit: 'addSlide', where: 'end', layout: 'Title Only', title })

export const moreDecks: readonly Specimen[] = [
  {
    name: 'slides',
    program: 'PowerPoint',
    make: () =>
      deck(
        [slide('First'), slide('Second'), slide('Third'), slide('Fourth')],
        [
          { edit: 'setNotes', slide: 'Slide 1', text: 'Say hello' },
          { edit: 'setBackground', slides: ['Slide 2'], background: '#174664' },
        ],
        [{ edit: 'moveSlides', slides: ['Slide 3'], where: 'start' }],
        [{ edit: 'deleteSlides', slides: ['Slide 4'] }],
      ),
    claims: [
      {
        line: 'D06',
        did: 'slides are added, one is moved to the front, one is deleted, and a background is set',
        file: {
          slides: 3,
          'Slide 1/Title 1 words': 'Third',
          'Slide 2/Title 1 words': 'First',
          'Slide 3/Title 1 words': 'Second',
          'Slide 3 background': '174664',
        },
        live: { slides: 3 },
        printed: { pages: 3, 'page 1 says Third': true, 'page 2 says First': true, 'page 3 says Second': true },
      },
      {
        line: 'D06',
        caps: ['SL-57'],
        did: 'notes of one line stay with their slide when another slide is moved in front. Notes of several lines are not compared',
        file: { 'Slide 2 notes': 'Say hello' },
      },
    ],
  },
  {
    name: 'styled-text',
    program: 'PowerPoint',
    make: () =>
      deck(
        [slide('Harbour review')],
        [
          {
            edit: 'addShape',
            slide: 'Slide 1',
            kind: 'rect',
            name: 'Words',
            position: place(60, 140, 400, 160),
            text: 'North berth\nSouth berth',
          },
        ],
        [
          { edit: 'setTextStyle', at: 'Slide 1/Words', style: { size: 20, bold: true, colour: '#C00000' } },
          { edit: 'setParagraphStyle', at: 'Slide 1/Words', style: { align: 'right' } },
          { edit: 'setShapeStyle', shapes: ['Slide 1/Words'], look: { fill: '#C6EFCE' } },
        ],
      ),
    claims: [
      {
        line: 'D07',
        did: 'the text of a shape gets a size, weight, colour and side',
        file: {
          'Slide 1/Words words': 'North berth\nSouth berth',
          'Slide 1/Words paragraph 1 size': 20,
          'Slide 1/Words paragraph 2 bold': true,
          'Slide 1/Words paragraph 1 colour': 'C00000',
          'Slide 1/Words paragraph 1 align': 'r',
          'Slide 1/Words fill': 'C6EFCE',
        },
        live: { 'Slide 1/Words size': 20 },
      },
    ],
  },
  {
    name: 'aligned-and-grouped',
    program: 'PowerPoint',
    make: () =>
      deck(
        [slide('Quays')],
        [
          { edit: 'addShape', slide: 'Slide 1', kind: 'rect', name: 'North', position: place(100, 150, 120, 40) },
          { edit: 'addShape', slide: 'Slide 1', kind: 'rect', name: 'Middle', position: place(180, 210, 80, 40) },
          { edit: 'addShape', slide: 'Slide 1', kind: 'rect', name: 'South', position: place(140, 330, 100, 40) },
        ],
        [
          {
            edit: 'arrangeShapes',
            shapes: ['Slide 1/North', 'Slide 1/Middle', 'Slide 1/South'],
            align: 'left',
            to: 'shapes',
          },
        ],
        [
          {
            edit: 'arrangeShapes',
            shapes: ['Slide 1/North', 'Slide 1/Middle', 'Slide 1/South'],
            distribute: 'down',
            to: 'shapes',
          },
        ],
        [{ edit: 'setPosition', shapes: ['Slide 1/South'], width: 200, height: 60 }],
        [{ edit: 'arrangeShapes', shapes: ['Slide 1/North'], order: 'front' }],
      ),
    claims: [
      {
        line: 'D08',
        did: 'three shapes are aligned on the left, spread evenly downwards, one is resized and one brought to the front',
        file: { 'Slide 1 order': 'Title 1 | Middle | South | North' },
        live: {
          'Slide 1/North left': 100,
          'Slide 1/Middle left': 100,
          'Slide 1/South left': 100,
          'Slide 1/Middle top': 240,
          'Slide 1/South top': 330,
          'Slide 1/South width': 200,
          'Slide 1/South height': 60,
        },
      },
    ],
  },
  {
    name: 'table',
    program: 'PowerPoint',
    make: () =>
      deck(
        [slide('Fees')],
        [
          {
            edit: 'addTable',
            slide: 'Slide 1',
            position: { x: 60, y: 140, width: 480, height: 120 },
            headingRow: true,
            bandedRows: true,
            totalRow: false,
            firstColumn: false,
            content: [
              ['Berth', 'Fee'],
              ['North', '120'],
              ['South', '80'],
            ],
          },
        ],
        [{ edit: 'mergeTableCells', table: 'Slide 1/Table 2', cells: 'A1:B1', merge: true }],
      ),
    claims: [
      {
        line: 'D09',
        did: 'a table is placed and its heading cells are merged',
        file: {
          'Slide 1/Table 2 rows': 3,
          'Slide 1/Table 2 columns': 2,
          'Slide 1/Table 2 A1 spans': 2,
          'Slide 1/Table 2 B1 covered': true,
          'Slide 1/Table 2 B3 words': '80',
          'Slide 1/Table 2 x': 60,
          'Slide 1/Table 2 wide': 480,
        },
      },
    ],
  },
]
