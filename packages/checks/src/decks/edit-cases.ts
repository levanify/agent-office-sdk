import { playbackCases } from './playback-cases.ts'
export interface EditCase {
  readonly edit: string
  readonly proves: string
  readonly inputs: readonly Readonly<Record<string, unknown>>[]
}
const title = 'Slide 1/Title 1',
  table = 'Slide 2/Table 2',
  chart = 'Slide 3/Chart 6',
  words = 'Slide 1/Content Placeholder 2'
const data = { labels: ['a', 'b'], series: [{ name: 'Services', values: [1, -2] }] }
export const everyEdit: readonly EditCase[] = [
  {
    edit: 'addInk',
    proves: 'D08',
    inputs: [
      {
        slide: 'Slide 2',
        name: 'Review',
        strokes: [
          [
            { x: 0.25, y: 0.25 },
            { x: 0.5, y: 0.75 },
            { x: 1, y: 0.5 },
          ],
        ],
      },
    ],
  },
  { edit: 'setShow', proves: 'D12', inputs: [{ loop: true, slides: { from: 1, to: 2 } }, { loop: true }] },
  {
    edit: 'setMedia',
    proves: 'D11',
    inputs: [
      { at: 'Slide 1', upload: 'u_audio', name: 'Voice', startMs: 200, endMs: 1600 },
      { at: 'Slide 1', upload: 'u_video', poster: 'u_poster', name: 'Clip' },
    ],
  },
  { edit: 'rename', proves: 'E01', inputs: [{ title: 'Näme & <more>' }] },
  {
    edit: 'addPicture',
    proves: 'D10',
    inputs: [
      { at: 'Slide 2', upload: 'u_logo', description: 'Again' },
      { at: 'Slide 1', upload: 'u_other', description: '' },
    ],
  },
  { edit: 'cropPicture', proves: 'D10', inputs: [{ picture: 'Slide 2/Picture 3', left: 0.1, bottom: 0.25 }] },
  { edit: 'replacePicture', proves: 'D10', inputs: [{ picture: 'Slide 2/Picture 3', upload: 'u_other' }] },
  {
    edit: 'addShape',
    proves: 'D04',
    inputs: [
      {
        slide: 'Slide 1',
        kind: 'star5',
        position: { x: -10, y: 0, width: 50, height: 50, rotation: 400 },
        text: 'a\tb\nc',
        look: { fill: { from: { theme: 'accent1' }, to: '#FFFFFF' }, line: 'none', shadow: {} },
      },
      {
        slide: 'Slide 1',
        kind: 'bentConnector3',
        position: { x: 10, y: 10, width: 50, height: 0 },
        look: { line: { colour: '#FF0000', dash: 'dashed', end: 'arrow' } },
      },
    ],
  },
  {
    edit: 'setDiagram',
    proves: 'D08',
    inputs: [
      {
        action: 'create',
        slide: 'Slide 1',
        layout: 'down',
        nodes: [{ id: 1, parent: null, text: 'Team' }],
        position: { x: 100, y: 50, width: 600, height: 280 },
      },
    ],
  },
  {
    edit: 'setModelView',
    proves: 'D10',
    inputs: [
      {
        action: 'create',
        slide: 'Slide 1',
        position: { x: 50, y: 50, width: 220, height: 150 },
        asset: {
          vertices: [
            { x: 1, y: 1, z: 1 },
            { x: 1, y: -1, z: 1 },
            { x: -1, y: 0, z: 0 },
          ],
          triangles: [{ a: 0, b: 1, c: 2 }],
          colour: '#6655DD',
        },
        camera: { distance: 5, fieldOfView: 48 },
        rotation: { x: 20, y: 10, z: 40 },
      },
    ],
  },
  {
    edit: 'setShapePath',
    proves: 'D04',
    inputs: [
      {
        operation: 'create',
        slide: 'Slide 1',
        vertices: [
          { x: 10, y: 20 },
          { x: 50, y: 70 },
          { x: 10, y: 140 },
        ],
      },
    ],
  },
  {
    edit: 'arrangeShapes',
    proves: 'D08',
    inputs: [
      { shapes: ['Slide 3/Title 1', 'Slide 3/TextBox 4'], align: 'left' },
      { shapes: ['Slide 3/Title 1'], order: 'front' },
    ],
  },
  {
    edit: 'copyShapes',
    proves: 'D08',
    inputs: [
      { shapes: [chart], to: 'Slide 1' },
      { shapes: [table, 'Slide 2/Picture 3'], to: 'Slide 2' },
    ],
  },
  {
    edit: 'copyFormat',
    proves: 'D08',
    inputs: [{ source: 'Slide 3/TextBox 4', targets: ['Slide 3/Oval 2'], attributes: ['fill', 'line'] }],
  },
  { edit: 'deleteShapes', proves: 'D11', inputs: [{ shapes: [title] }, { shapes: [chart, 'Slide 3/Title 1'] }] },
  {
    edit: 'groupShapes',
    proves: 'D08',
    inputs: [
      { shapes: ['Slide 3/Group 5'], group: false },
      { shapes: ['Slide 3/Group 5', 'Slide 3/TextBox 4'], group: true },
    ],
  },
  {
    edit: 'setPosition',
    proves: 'D08',
    inputs: [
      { shapes: ['Slide 3/Group 5'], rotation: 30, width: 400 },
      { shapes: [table], width: 300, height: 90 },
      { shapes: ['Slide 2/Picture 3'], height: 20, flipH: true },
      { shapes: ['Slide 3/Oval 2'], moveX: 40 },
    ],
  },
  {
    edit: 'setShapeStyle',
    proves: 'D04',
    inputs: [
      {
        shapes: ['Slide 3/TextBox 4'],
        look: {
          fill: '#102030',
          line: { colour: { theme: 'accent2', lighter: 0.4 }, width: 3 },
          textBox: { fit: 'shrink', anchor: 'middle', inset: { left: 2 } },
          description: 'x',
        },
      },
    ],
  },
  {
    edit: 'addSlide',
    proves: 'D06',
    inputs: [
      { layout: 'Title Only', where: 'start', title: 'Now first' },
      { layout: 'Two Content', where: { before: 'Slide 2' }, texts: ['a', 'b'], notes: 'n' },
    ],
  },
  {
    edit: 'deleteSlides',
    proves: 'D06',
    inputs: [{ slides: ['Slide 3', 'Slide 1'] }, { slides: ['Slide 1', 'Slide 2', 'Slide 3'] }],
  },
  { edit: 'duplicateSlide', proves: 'D06', inputs: [{ slide: 'Slide 1' }, { slide: 'Slide 3', where: 'start' }] },
  { edit: 'moveSlides', proves: 'D06', inputs: [{ slides: ['Slide 3', 'Slide 1'], where: 'end' }] },
  {
    edit: 'setBackground',
    proves: 'D03',
    inputs: [
      { slides: ['Slide 1', 'Slide 2'], background: { upload: 'u_logo' } },
      { slides: ['Slide 1'], background: { theme: 'dark1' } },
    ],
  },
  {
    edit: 'setFooter',
    proves: 'D06',
    inputs: [
      { number: true, date: true, text: 'Confidential' },
      { slides: ['Slide 2'], date: '1 May' },
    ],
  },
  {
    edit: 'addMekko',
    proves: 'D04',
    inputs: [
      {
        slide: 'Slide 1',
        mode: 'percent',
        position: { x: 80, y: 140, width: 600, height: 250 },
        series: ['Base', 'New'],
        columns: [
          { label: 'East', values: [30, 10] },
          { label: 'West', values: [10, 50] },
        ],
      },
    ],
  },
  {
    edit: 'setPrintMaster',
    proves: 'D11',
    inputs: [
      { kind: 'handout', header: 'Board meeting', slots: 2 },
      { kind: 'notes', footer: 'Private' },
    ],
  },
  {
    edit: 'setNotes',
    proves: 'D11',
    inputs: [
      { slide: 'Slide 1', text: '' },
      { slide: 'Slide 2', text: 'New\nnotes' },
    ],
  },
  {
    edit: 'setSlideNumbers',
    proves: 'D06',
    inputs: [{ slides: ['Slide 2'], format: 'Page {n}', start: 5 }, { format: '{n}' }, { start: 0 }],
  },
  {
    edit: 'setSection',
    proves: 'D06',
    inputs: [
      { slides: ['Slide 2'], name: 'Review', collapsed: true },
      { slides: ['Slide 2', 'Slide 3'], name: 'Appendix' },
    ],
  },
  {
    edit: 'setDesignLayout',
    proves: 'D03',
    inputs: [
      { action: 'bind', layout: 'Two Content', slide: 'Slide 1' },
      { action: 'createMaster', layout: 'Blank', name: 'Review' },
      { action: 'createLayout', layout: 'Title Only', name: 'Start' },
    ],
  },
  {
    edit: 'setTheme',
    proves: 'D03',
    inputs: [
      { scope: { slide: 'Slide 1' }, colors: { accent1: '#115577' }, fonts: { heading: 'Georgia' } },
      { scope: 'all', fonts: { body: 'Aptos' } },
    ],
  },
  {
    edit: 'setSlideSize',
    proves: 'D08',
    inputs: [
      { width: 480, height: 720, orientation: 'portrait', resizePolicy: 'fit' },
      { width: 720, height: 480, orientation: 'landscape', resizePolicy: 'crop' },
    ],
  },
  {
    edit: 'setSlide',
    proves: 'D06',
    inputs: [
      { slide: 'Slide 2', hidden: true, section: 'Second' },
      { slide: 'Slide 1', layout: 'Two Content' },
    ],
  },
  {
    edit: 'addTable',
    proves: 'D09',
    inputs: [
      {
        slide: 'Slide 1',
        position: { x: 10, y: 10, width: 200 },
        content: [
          ['1', null],
          ['', 'x'],
        ],
        style: 'Light Style 2',
      },
    ],
  },
  { edit: 'deleteTableColumns', proves: 'D09', inputs: [{ table, columns: [1, 3] }] },
  { edit: 'deleteTableRows', proves: 'D09', inputs: [{ table, rows: [2] }] },
  { edit: 'insertTableColumns', proves: 'D09', inputs: [{ table, before: 4, content: [['n']] }] },
  { edit: 'insertTableRows', proves: 'D09', inputs: [{ table, before: 1, content: [['x', null, 'z']] }] },
  { edit: 'mergeTableCells', proves: 'D09', inputs: [{ table, cells: 'A1:B2', merge: true }] },
  {
    edit: 'setTableCells',
    proves: 'D09',
    inputs: [
      { table, cells: 'B2', content: [['121']], style: { fill: '#FFFF00', borders: { all: { width: 2 } } } },
      { table, cells: 'all', style: { anchor: 'bottom' } },
    ],
  },
  {
    edit: 'setTableLayout',
    proves: 'D09',
    inputs: [{ table, bandedRows: false, columnWidths: [50, 60, 70], style: 'Medium Style 2 - Accent 6' }],
  },
  {
    edit: 'replaceText',
    proves: 'D07',
    inputs: [
      { find: 'point', replacement: 'reason' },
      { find: 'GREW', replacement: '', matchCase: false },
    ],
  },
  ...playbackCases(title),
  { edit: 'moveParagraphs', proves: 'D07', inputs: [{ at: words, paragraphs: [2], to: 1 }] },
  {
    edit: 'applyProofing',
    proves: 'D07',
    inputs: [
      {
        at: words,
        language: 'en-US',
        was: '6b813ed750fc76851668efaec5df7c0c',
        fixes: [{ from: 0, to: 5, replacement: 'Opening' }],
      },
    ],
  },
  {
    edit: 'setParagraphStyle',
    proves: 'D07',
    inputs: [{ at: words, style: { bullet: { numbers: '1.' }, level: 2, align: 'centre', spaceBefore: 6 } }],
  },
  {
    edit: 'setTextStyle',
    proves: 'D07',
    inputs: [
      {
        at: title,
        part: { from: 0, to: 7 },
        style: { bold: true, size: 20, colour: { theme: 'accent2' }, font: 'Arial', highlight: '#FFFF00' },
      },
      { at: `${table}/B2`, style: { italic: true } },
    ],
  },
  {
    edit: 'setText',
    proves: 'D07',
    inputs: [
      { at: title, text: 'a\tb\nc & <d> \u{1F600}' },
      { at: `${table}/C3`, text: '' },
      { at: title, text: '13', part: { find: '12' } },
    ],
  },
  { edit: 'addChart', proves: 'H01', inputs: [{ on: 'Slide 1', kind: 'bar', title: 'Parts', data }] },
  { edit: 'setChartData', proves: 'H03', inputs: [{ chart, data }] },
  {
    edit: 'addSeries',
    proves: 'H04',
    inputs: [
      {
        chart,
        data: { series: [{ name: 'Margin', values: [0.2, null, 0.3], format: '0%' }] },
        kind: 'line',
        axis: 'second',
      },
    ],
  },
  { edit: 'removeSeries', proves: 'H04', inputs: [{ chart, series: 'Services' }] },
  { edit: 'moveSeries', proves: 'H04', inputs: [{ chart, series: 'Devices', to: 1 }] },
  { edit: 'setSeries', proves: 'H05', inputs: [{ chart, series: 'Devices', kind: 'line' }] },
  { edit: 'setAxis', proves: 'H06', inputs: [{ chart, axis: 'values', least: 0, most: 400, format: '#,##0' }] },
  { edit: 'setChartText', proves: 'H07', inputs: [{ chart, title: 'Said better', legend: 'bottom' }] },
  { edit: 'setChartStyle', proves: 'H07', inputs: [{ chart, gap: 60, colours: [{ theme: 'accent3' }] }] },
  { edit: 'copyChart', proves: 'H10', inputs: [{ chart, to: 'Slide 1' }] },
  {
    edit: 'linkTo',
    proves: 'L01',
    inputs: [
      { at: title, part: { find: '12%' }, artifact: 'a_1', address: 'Model!C12' },
      { at: `${table}/B2`, artifact: 'a_1', address: 'Model!C12' },
    ],
  },
  { edit: 'addComment', proves: 'D07', inputs: [{ at: `${table}/B2`, text: 'Which year?' }] },
  {
    edit: 'citeSource',
    proves: 'L05',
    inputs: [{ at: 'Slide 3/TextBox 4', web: 'https://example.com/r', quote: '60' }],
  },
  { edit: 'removeSource', proves: 'L05', inputs: [{ at: table }] },
]
