import { isRefusal } from '@office/core'
import { bytesOfText } from '@office/ooxml'
import { expect, it } from 'vitest'
import { cellsIn, openFiles, sent, sheetWith } from './changed-in-office.ts'
import { agentOf, good, idIn, numberIn } from './test-office.ts'

it('T14 honors explicit text settings on a delegated worksheet download without changing the original [cap:SH-76]', async () => {
  const files = await openFiles()
  try {
    const { boss, mia, acme } = files,
      who = await agentOf(mia)
    const id = await sheetWith(boss, 'Units', [[1.25, '002', '=A1*2']], acme.shared)
    const original = numberIn(await boss.read(id))
    const answer = await who.send('download', {
      id,
      format: 'csv',
      delimited: { locale: 'de-DE', encoding: 'utf-16le' },
    })
    expect(isRefusal(answer) ? answer.refused : answer['status']).toBe('ready')
    const response = await fetch(idIn(good(answer), 'url'))
    expect(response.headers.get('content-type')).toBe('text/csv; charset=utf-16le')
    expect(Buffer.from(await response.arrayBuffer()).toString('utf16le')).toBe('\uFEFF"1,25",002,"2,5"\r\n')
    expect(numberIn(await boss.read(id))).toBe(original)
  } finally {
    await files.close()
  }
})
it('T14 creates a workbook from a tab upload using the supplied decimal convention and literal identifiers [cap:SH-76]', async () => {
  const files = await openFiles()
  try {
    const { boss, acme } = files
    const from = await sent(boss, 'Accounts.csv', bytesOfText('1.234\t010\tLondon, UK, West, Unit 2'))
    const answer = await boss.send('create', {
      type: 'spreadsheet',
      title: 'Received',
      in: acme.shared,
      from,
      delimited: { delimiter: 'tab', locale: 'de-DE', encoding: 'utf-8' },
      changeId: boss.changeId(),
    })
    expect(isRefusal(answer) ? answer.refused : answer['status']).toBe('done')
    expect(await cellsIn(boss, idIn(good(answer)), 'Sheet1!A1:C1')).toEqual([[1234, '010', 'London, UK, West, Unit 2']])
  } finally {
    await files.close()
  }
})
