import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import type { Desk } from '../../factory/native/drive.ts'
import { openFolder, whatReachesOut } from '../../factory/native/outside-files.ts'
import { document, workbook } from '../../factory/native/specimen.ts'
import { Store } from '../../factory/native/store.ts'

const sums = (text: string): Uint8Array => workbook([{ edit: 'setCells', at: 'Sheet1!A1', values: [[20], [text]] }])
const linked = (): Uint8Array => {
  const file = OfficePackage.open(sums('=A1'))
  file.setBytes('xl/externalLinks/externalLink1.xml', new Uint8Array(), 'application/xml')
  return file.save()
}
const desk = (opened: (program: string) => void, shows: string): Desk => ({
  windows: () => [],
  openNames: () => [],
  start: (program, papers) => {
    opened(program)
    writeFileSync(papers.saved, readFileSync(papers.source))
    return {
      ended: () => ({ code: 0, out: 'opened as\u001Fit\u001ESheet1!A2 shown\u001F' + shows, says: '' }),
      stop: () => undefined,
    }
  },
  close: () => undefined,
  now: () => 0,
  pause: () => Promise.resolve(),
})
async function told(shows: string) {
  const folder = mkdtempSync(join(tmpdir(), 'opens-')),
    opened = new Set<string>()
  try {
    writeFileSync(join(folder, 'sum.xlsx'), sums('=A1*2'))
    writeFileSync(join(folder, 'web.xlsx'), linked())
    writeFileSync(
      join(folder, 'text.docx'),
      document([{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Hi' }] }]),
    )
    writeFileSync(join(folder, 'shown.json'), JSON.stringify({ 'sum.xlsx': { 'Sheet1!A2': '40' } }))
    const result = await openFolder(
      desk((program) => opened.add(program), shows),
      new Store(join(folder, 'store')),
      folder,
      { each: 1000, patience: 1000 },
      () => undefined,
    )
    return { opened: [...opened], good: Object.fromEntries(result.told.map((one) => [one.name, one.good])) }
  } finally {
    rmSync(folder, { recursive: true, force: true })
  }
}
it('M04 opens the files of a folder in their programs, and leaves out one with links to other files', async () => {
  expect(await told('40')).toEqual({
    opened: ['Word', 'Excel'],
    good: { 'sum.xlsx': true, 'text.docx': true, 'web.xlsx': false },
  })
})
it('M04 names a file whose cell shows something else in Excel', async () => {
  expect((await told('41')).good).toEqual({ 'sum.xlsx': false, 'text.docx': true, 'web.xlsx': false })
})
it('M04 lets an ordinary workbook through', () => {
  expect(whatReachesOut(sums('=SUM(A1:A1)'))).toBeUndefined()
})
