import type { RawEdit } from '@office/core'

export interface Prepared {
  readonly type: 'spreadsheet' | 'deck' | 'document'
  readonly edits: readonly RawEdit[]
  readonly remark: RawEdit
  readonly before: Readonly<Record<string, readonly RawEdit[]>>
}
const web = 'https://example.com/report',
  series = [
    { name: 'Devices', values: [40, 42, 45] },
    { name: 'Services', values: [20, 26, 34] },
    { name: 'Cloud', values: [10, 18, 30] },
  ],
  labels = ['2023', '2024', '2025'],
  steps = [{ name: 'Step', values: [40, -12, 30] }]
const margin = { name: 'Margin', values: [0.2, 0.21, 0.24] },
  withMargin = { labels, series: [...series, margin] },
  place = { x: 60, y: 200, width: 300, height: 180 }
const spreadsheet: Prepared = {
  type: 'spreadsheet',
  edits: [
    { edit: 'renameSheet', sheet: 'Sheet1', name: 'Revenue' },
    ...['Costs', 'Deals'].map((name) => ({ edit: 'addSheet', name })),
    {
      edit: 'setCells',
      at: 'Revenue!A1',
      values: [
        ['Revenue by year', 'Devices', 'Services', 'Margin', 'Cloud'],
        ['2022', 40, 20, 0.1, 5],
        ['2023', 42, 26, 0.12, 9],
        ['2024', '=E4*2', 34, 0.14, 15],
        ['2025', 47, 39, 0.11, 24],
        ['2026', 52, 41, 0.16, 33],
        ['2027', 55, 44, 0.17, 41],
      ],
    },
    {
      edit: 'setCells',
      at: 'Revenue!A8',
      values: [
        ['Report', 10],
        ['Other', 60],
        ['More', 5, 5],
        ['Rest', 1, 2],
        ['Total', '=SUM(B3:B11)', '=SUM(C3:C11)', '=B3*2'],
      ],
    },
    {
      edit: 'setCells',
      at: 'Revenue!A15',
      values: [
        ['Team', '2025', '2026'],
        ['Sales', 4, 5],
        ['Service', 6, 7],
      ],
    },
    {
      edit: 'setCells',
      at: 'Revenue!J2',
      values: [
        ['=B12', 10, 20],
        [30, null, null],
        [40, null, null],
      ],
    },
    {
      edit: 'setCells',
      at: 'Deals!A1',
      values: [
        ['Name', 'Price'],
        ['Ash', 3],
        ['Birch', 7],
      ],
    },
    { edit: 'setTable', range: 'Deals!A1:B3', name: 'Deals' },
    { edit: 'setName', name: 'Rate', means: 'Revenue!D3' },
    { edit: 'addChart', on: 'Revenue!H2', kind: 'column', name: 'Chart 1', data: { range: 'Revenue!A1:D6' } },
    {
      edit: 'addChart',
      on: 'Revenue!H20',
      kind: 'bridge',
      name: 'Bridge',
      data: { labels: ['2023', '2024', '2025'], series: steps },
    },
    { edit: 'addChart', on: 'Revenue!H40', kind: 'column', name: 'Logo', data: { range: 'Revenue!A1:B6' } },
  ],
  remark: { edit: 'addComment', at: 'Revenue!A3', text: 'Is this all?' },
  before: {
    setPivot: [
      { edit: 'addSheet', name: 'Summary' },
      {
        edit: 'setCells',
        at: 'Deals!D1',
        values: [
          ['Region', 'Quarter', 'Revenue'],
          ['East', 'Q1', 10],
          ['West', 'Q2', 12],
        ],
      },
      { edit: 'setTable', range: 'Deals!D1:F3', name: 'Sales' },
    ],
    confirmResults: [{ edit: 'setCells', at: 'Revenue!E4', values: [[16]] }],
    updateLinks: [{ edit: 'linkTo', at: 'Revenue!B8', artifact: 'a_1', address: 'Model!C12' }],
    removeLink: [{ edit: 'linkTo', at: 'Revenue!B8', artifact: 'a_1', address: 'Model!C12' }],
    removeSource: [{ edit: 'citeSource', at: 'Revenue!B9', web }],
  },
}
const words = {
    edit: 'addSlide',
    layout: 'Title and Content',
    where: 'start',
    title: 'Points',
    texts: ['First point\nSecond point'],
  },
  last = { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Next' }
const deck: Prepared = {
  type: 'deck',
  edits: [
    { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Click to read: up 12%' },
    { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Second' },
    {
      edit: 'addPicture',
      at: 'Slide 1',
      upload: 'u_logo',
      description: 'Logo',
      name: 'Picture 2',
      position: { x: 60, y: 60, width: 120 },
    },
    ...[1, 2].map((i) => ({
      edit: 'addShape',
      slide: 'Slide 1',
      kind: 'rect',
      position: { x: 60 * i, y: 400, width: 40, height: 40 },
      name: `Box ${i}`,
    })),
    { edit: 'groupShapes', shapes: ['Slide 1/Box 1', 'Slide 1/Box 2'], group: true },
    {
      edit: 'addTable',
      slide: 'Slide 1',
      name: 'Table 3',
      position: { x: 60, y: 140, width: 600 },
      content: [
        ['In millions', '2026', '2027'],
        ['Revenue', '120', '130'],
        ['Costs', '80', '82'],
      ],
      headingRow: true,
    },
    { edit: 'addChart', on: 'Slide 1', kind: 'column', name: 'Chart 1', data: { labels, series }, position: place },
    {
      edit: 'addChart',
      on: 'Slide 1',
      kind: 'bridge',
      name: 'Bridge',
      data: { labels, series: steps },
      position: place,
    },
  ],
  remark: { edit: 'addComment', at: 'Slide 1/Title 1', text: 'Is this all?' },
  before: {
    updateLinks: [
      { edit: 'linkTo', at: 'Slide 1/Title 1', part: { find: '12%' }, artifact: 'a_1', address: 'Model!C12' },
    ],
    moveParagraphs: [words],
    applyProofing: [words],
    setShow: [last, last],
    copyFormat: [
      last,
      ...['ellipse', 'rect'].map((kind, i) => ({
        edit: 'addShape',
        slide: 'Slide 3',
        kind,
        position: { x: 60 + 200 * i, y: 300, width: 100, height: 60 },
      })),
    ],
    setSeries: [{ edit: 'setChartData', chart: 'Slide 1/Chart 1', data: withMargin }],
    removeLink: [
      { edit: 'linkTo', at: 'Slide 1/Title 1', part: { find: '12%' }, artifact: 'a_1', address: 'Model!C12' },
    ],
    removeSource: [{ edit: 'citeSource', at: 'Slide 1/Title 1', web }],
  },
}
const document: Prepared = {
  type: 'document',
  edits: [
    {
      edit: 'insertBlocks',
      where: 'start',
      blocks: [
        { paragraph: 'Revenue grew 12% in the second quarter' },
        { paragraph: 'Results', named: 'Heading 1' },
        { paragraph: 'Margins held.' },
        {
          table: {
            content: [
              ['USD million', '2025', '2026'],
              ['Retail', '48', '57'],
              ['Total', '88', '98'],
            ],
            headingRows: 1,
            totalRow: true,
          },
        },
        { picture: { upload: 'u_logo', description: 'Logo' } },
      ],
    },
    { edit: 'addFootnote', at: 'paragraph 3', behind: 'held', text: 'Before one-off items' },
    {
      edit: 'addChart',
      where: { after: 'paragraph 3' },
      kind: 'column',
      data: { labels, series: [...series, { name: 'Margin', values: [12, 14, 17] }] },
    },
  ],
  remark: { edit: 'addComment', at: 'paragraph 1', text: 'Is this all?' },
  before: {
    populate: [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Dear {{client}}' }] }],
    addSeries: [{ edit: 'removeSeries', chart: 'chart 1', series: 'Margin' }],
    setFinanceParts: [
      { edit: 'deleteBlocks', blocks: ['chart 1'] },
      { edit: 'addChart', where: { after: 'paragraph 3' }, kind: 'bridge', data: { labels, series: steps } },
    ],
    updateContents: [{ edit: 'insertContents', where: 'start', from: 1, to: 3, title: 'Contents' }],
    updateLinks: [{ edit: 'linkTo', at: 'paragraph 1', part: { find: '12%' }, artifact: 'a_1', address: 'Model!C12' }],
    removeLink: [{ edit: 'linkTo', at: 'paragraph 1', part: { find: '12%' }, artifact: 'a_1', address: 'Model!C12' }],
    removeSource: [{ edit: 'citeSource', at: 'paragraph 1', web }],
  },
}
export const filesForExamples: readonly Prepared[] = [spreadsheet, deck, document]
