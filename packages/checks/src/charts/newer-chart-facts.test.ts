import { packFiles, unpackFiles } from '@office/ooxml'
import type { WorkbookEdit } from '@office/sheet'
import { describe, expect, it } from 'vitest'
import { factsIn } from '../../factory/native/facts.ts'
import { deck, workbook } from '../../factory/native/specimen.ts'

const shop: readonly WorkbookEdit[] = [
  {
    edit: 'setCells',
    at: 'Sheet1!A1',
    values: [
      ['Group', 'Item', 'Sales'],
      ['Clothes', 'Shoes', 30],
      ['Clothes', 'Hats', 10],
      ['Tech', 'Phones', 20],
    ],
  },
  { edit: 'addChart', on: 'Sheet1!F1', kind: 'treemap', title: 'Shop', data: { range: 'Sheet1!A1:C4' } },
]
function throughHiddenNames(made: Uint8Array): Uint8Array {
  const cells: string[] = [],
    files = new Map(unpackFiles(made)),
    rewrite = (ending: string, change: (text: string) => string): void => {
      for (const [path, bytes] of files)
        if (path.endsWith(ending)) files.set(path, new TextEncoder().encode(change(new TextDecoder().decode(bytes))))
    }
  rewrite('charts/chartEx1.xml', (text) =>
    text
      .replaceAll(/<cx:lvl .*?<\/cx:lvl>/g, '')
      .replaceAll(/<cx:f>([^<]*)<\/cx:f>/g, (_, at: string) => {
        cells.push(at)
        return '<cx:f>_xlchart.v1.' + (cells.length - 1) + '</cx:f>'
      })
      .replace(/<cx:rich>.*?<\/cx:rich>/, '<cx:txData><cx:v>Shop</cx:v></cx:txData>'),
  )
  rewrite('xl/workbook.xml', (text) =>
    text.replace(
      '</sheets>',
      '</sheets><definedNames>' +
        cells.map((at, n) => '<definedName name="_xlchart.v1.' + n + '" hidden="1">' + at + '</definedName>').join('') +
        '</definedNames>',
    ),
  )
  return packFiles([...files].map(([path, bytes]) => ({ path, bytes, squeeze: true })))
}
const told = {
  'Sheet1 charts': 1,
  'Sheet1 chart 1 kinds': 'treemap',
  'Sheet1 chart 1 title': 'Shop',
  'Sheet1 chart 1 series': 1,
  'Sheet1 chart 1 series 1 name': 'Sales',
  'Sheet1 chart 1 series 1 labels from': 'Sheet1!$A$2:$B$4',
  'Sheet1 chart 1 series 1 labels': '0=Clothes > Shoes; 1=Clothes > Hats; 2=Tech > Phones',
  'Sheet1 chart 1 series 1 values from': 'Sheet1!$C$2:$C$4',
  'Sheet1 chart 1 series 1 values': '0=30; 1=10; 2=20',
  'names shown': 'none',
}

describe('what the Office check reads of the newer charts', () => {
  it.each([
    ['its own numbers', (made: Uint8Array) => made],
    ['only the hidden names of Excel', throughHiddenNames],
  ] as const)('H12 reads the groups and numbers of a treemap that holds %s [cap:SH-55]', (_, given) => {
    expect(Object.fromEntries(factsIn.Excel(given(workbook(shop))))).toMatchObject(told)
  })
  it('H12 sees when a hidden name of a chart comes out [cap:SH-55]', () => {
    const files = [...unpackFiles(throughHiddenNames(workbook(shop)))].map(([path, bytes]) => ({
      path,
      squeeze: true,
      bytes: new TextEncoder().encode(
        new TextDecoder().decode(bytes).replace('_xlchart.v1.0" hidden="1"', '_xlchart.v1.0"'),
      ),
    }))
    expect(factsIn.Excel(packFiles(files)).get('names shown')).toBe('_xlchart.v1.0')
  })
  it('H12 reads a funnel on a slide [cap:SH-55]', () => {
    const made = deck(
      [{ edit: 'addSlide', where: 'end', layout: 'Title Only', title: 'Visits' }],
      [
        {
          edit: 'addChart',
          on: 'Slide 1',
          kind: 'funnel',
          title: 'From visit to order',
          data: { labels: ['Visits', 'Orders'], series: [{ name: 'People', values: [900, 180] }] },
        },
      ],
    )
    expect(Object.fromEntries(factsIn.PowerPoint(made))).toMatchObject({
      'Slide 1 chart 1 kinds': 'funnel',
      'Slide 1 chart 1 title': 'From visit to order',
      'Slide 1 chart 1 series 1 name': 'People',
      'Slide 1 chart 1 series 1 labels': '0=Visits; 1=Orders',
      'Slide 1 chart 1 series 1 values': '0=900; 1=180',
    })
  })
})
