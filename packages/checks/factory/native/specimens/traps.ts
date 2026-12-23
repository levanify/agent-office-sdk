import { packFiles, unpackFiles } from '@office/ooxml'
import type { Program } from '../programs.data.ts'
import { deck, document, type Specimen, workbook } from '../specimen.ts'

function changed(bytes: Uint8Array, part: string, change: (text: string) => string): Uint8Array {
  const files = new Map(unpackFiles(bytes)),
    before = new TextDecoder().decode(files.get(part)),
    after = change(before)
  if (after === before) throw new Error('Nothing changed in ' + part)
  files.set(part, new TextEncoder().encode(after))
  return packFiles([...files].map(([path, its]) => ({ path, bytes: its, squeeze: true })))
}
const total = (): Uint8Array => workbook([{ edit: 'setCells', at: 'Sheet1!A1', values: [[1], [2], ['=A1+A2']] }])
const page = (): Uint8Array => document([{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Harbour' }] }])
const slide = (): Uint8Array => deck([{ edit: 'addSlide', layout: 'Title Only', title: 'Harbour' }])
const damaged = (program: Program, make: () => Uint8Array): Specimen => ({
  name: 'damaged',
  program,
  make,
  claims: [],
  trap: 'damaged file',
})
const wrong = (program: Program, make: () => Uint8Array, fact: string): Specimen => ({
  name: 'wrong',
  program,
  make,
  claims: [{ line: 'M04', did: 'a result is expected that is wrong on purpose', file: { [fact]: 'wrong on purpose' } }],
  trap: 'wrong expectation',
})

export const traps: readonly Specimen[] = [
  {
    name: 'false-saved-result',
    program: 'Excel',
    make: () => changed(total(), 'xl/worksheets/sheet1.xml', (text) => text.replace('<v>3</v>', '<v>999</v>')),
    claims: [
      { line: 'M04', did: 'Excel works out again a file with a false saved result', live: { 'Sheet1!A3 shown': 3 } },
    ],
    trap: 'false saved result',
  },
  wrong('Excel', total, 'Sheet1!A3 value'),
  wrong('Word', page, 'paragraph 1 text'),
  wrong('PowerPoint', slide, 'Slide 1/Title 1 words'),
  damaged('Excel', () => changed(total(), 'xl/worksheets/sheet1.xml', (text) => text.replace('</sheetData>', ''))),
  damaged('Word', () => changed(page(), 'word/document.xml', (text) => text.replace('</w:body>', ''))),
  damaged('PowerPoint', () =>
    changed(slide(), 'ppt/slides/slide-00000001.xml', (text) => text.replace('</p:spTree>', '')),
  ),
]
