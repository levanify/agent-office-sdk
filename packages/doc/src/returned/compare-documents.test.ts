import { expect, it } from 'vitest'
import * as api from '../public.ts'
import { done, host } from '../layout/section-widths.cases.ts'

type Edits = readonly api.DocumentEdit[]
const written = (paragraphs: readonly string[], more: Edits = []) => {
  const file = api.documents.create('Plan', host),
    blocks = paragraphs.map((paragraph) => ({ paragraph }))
  done(file.edit([{ edit: 'insertBlocks', where: 'end', blocks }, ...more]))
  return done(file.save())
}
const ready = () => {
  expect(Object.keys(api.documents)).toContain('compare')
}
const opening = 'Revenue grew strongly across every region this year.',
  costs = 'Costs stayed below the annual budget.',
  outlook = 'The board expects demand to recover during spring.',
  risk = 'Currency movements remain the largest open risk.'

it('W01 aligns two separately written documents and reports inserted, removed, moved and changed words with both places [cap:DO-61]', () => {
  ready()
  const left = written([opening, costs, outlook, 'Appendix figures follow.']),
    right = written([
      outlook,
      'A completely new paragraph about hiring plans.',
      opening,
      costs.replace('annual', 'quarterly'),
    ]),
    { differences } = api.documents.compare(left, right, ['words'])
  expect(differences).toEqual([
    { category: 'words', change: 'removed', left: 'paragraph 4', textBefore: 'Appendix figures follow.' },
    { category: 'words', change: 'moved', left: 'paragraph 3', right: 'paragraph 1', textAfter: outlook },
    {
      category: 'words',
      change: 'inserted',
      right: 'paragraph 2',
      textAfter: 'A completely new paragraph about hiring plans.',
    },
    {
      category: 'words',
      change: 'changed',
      left: 'paragraph 2',
      right: 'paragraph 4',
      textBefore: costs,
      textAfter: costs.replace('annual', 'quarterly'),
    },
  ])
  expect(api.documents.compare(left, left)).toEqual({ differences: [], notCompared: [] })
})
it('W01 compares resolved formatting apart from words and page geometry [cap:DO-61]', () => {
  ready()
  const left = written([opening, costs]),
    right = written(
      [opening, costs],
      [
        { edit: 'setTextStyle', at: 'paragraph 1', part: { find: 'every region' }, style: { bold: true, size: 14 } },
        { edit: 'setParagraphStyle', at: 'paragraph 2', style: { align: 'centre' } },
        { edit: 'setSection', section: 'all', direction: 'landscape' },
      ],
    ),
    { differences } = api.documents.compare(left, right),
    formatting = differences.filter((d) => d.category === 'formatting'),
    layout = differences.filter((d) => d.category === 'layout')
  expect(differences.some((d) => d.category === 'words')).toBe(false)
  expect(formatting).toMatchObject([
    { left: 'paragraph 1', right: 'paragraph 1', text: 'every region' },
    { left: 'paragraph 2', right: 'paragraph 2', textBefore: 'align: left', textAfter: 'align: center' },
  ])
  expect(formatting[0]?.textBefore).toMatch(/size: 10.*bold: no|bold: no.*size: 10/)
  expect(formatting[0]?.textAfter).toMatch(/size: 14.*bold: yes|bold: yes.*size: 14/)
  expect(layout).toHaveLength(1)
  expect(layout[0]).toMatchObject({ left: 'section 1', right: 'section 1' })
  expect(layout[0]?.textAfter).toContain('width: 841.9')
  expect(api.documents.compare(left, right, ['layout']).differences).toEqual(layout)
  const direct = written([opening], [{ edit: 'setTextStyle', at: 'paragraph 1', style: { size: 10 } }])
  expect(api.documents.compare(written([opening]), direct).differences).toEqual([])
})
it('W01 compares rows and cells, marks uncertain pairs and names content it did not compare [cap:DO-61]', () => {
  ready()
  const table = (rows: readonly (readonly string[])[]): api.DocumentEdit => ({
      edit: 'addTable',
      where: 'end',
      content: rows.map((row) => [...row]),
      headingRows: 1,
      totalRow: false,
    }),
    left = written(
      [opening],
      [
        table([
          ['Region', 'Sales'],
          ['North', '10'],
          ['South', '20'],
        ]),
      ],
    ),
    right = written(
      [opening],
      [
        table([
          ['Region', 'Sales'],
          ['East', '30'],
          ['North', '10'],
          ['South', '25'],
        ]),
      ],
    )
  expect(api.documents.compare(left, right, ['words']).differences).toMatchObject([
    { change: 'inserted', right: 'table 1 row 2', textAfter: 'East | 30' },
    { change: 'changed', left: 'table 1 B3', right: 'table 1 B4', textBefore: '20', textAfter: '25' },
  ])
  const content = [
      ['Region', 'Sales'],
      ['North', '10'],
      ['South', '20'],
    ],
    fill: api.DocumentEdit = { edit: 'setTableCells', table: 'table 1', cells: 'B2', style: { fill: '#FFEE00' } },
    shaded = api.documents.compare(left, written([opening], [table(content), fill])).differences
  expect(shaded).toMatchObject([{ category: 'formatting', left: 'table 1 B2', right: 'table 1 B2' }])
  expect(shaded).toHaveLength(1)
  expect(shaded[0]?.textAfter).toBe('fill: #FFEE00')
  const equation: api.DocumentEdit = {
    edit: 'equation',
    at: 'paragraph 1',
    offset: 7,
    expression: 'x=1',
  }
  expect(api.documents.compare(written([opening], [equation]), written([opening], [equation])).notCompared).toEqual([
    'paragraph 1',
  ])
  const repeated = api.documents.compare(written([risk, risk, opening]), written([opening, risk]), ['words'])
  expect(repeated.differences.some((d) => d.uncertain === true)).toBe(true)
})
it('W01 compares two tables of 2,000 rows without reading the whole table again for every cell [cap:DO-61]', () => {
  const listed = (changed: number) =>
      written(
        [opening],
        [
          {
            edit: 'insertBlocks',
            where: 'end',
            blocks: [
              {
                table: {
                  headingRows: 0,
                  totalRow: false,
                  content: Array.from({ length: 2_000 }, (_, i) => [`Order ${i}`, i === changed ? 'Late' : 'Paid']),
                },
              },
            ],
          },
        ],
      ),
    { differences } = api.documents.compare(listed(-1), listed(1_500), ['words'])
  expect(differences).toEqual([
    {
      category: 'words',
      change: 'changed',
      left: 'table 1 B1501',
      right: 'table 1 B1501',
      textBefore: 'Paid',
      textAfter: 'Late',
    },
  ])
}, 15_000)
