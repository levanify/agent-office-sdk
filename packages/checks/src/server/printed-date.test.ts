import { expect, it } from 'vitest'
import { bytesAt } from '../access/marked-files.ts'
import { realOffice } from '../access/office-with-real-files.ts'
import { pagesIn } from '../engines/read-pages.ts'
import { company, good, idIn } from './test-office.ts'

const wordsOf = (bytes: Uint8Array): string =>
  pagesIn(bytes)
    .flatMap(({ words }) => words.map((word) => word.text))
    .join(' ')
const inWords = (at: Date, timeZone: string): RegExp => {
  const said = new Intl.DateTimeFormat('en-US', {
    timeZone,
    year: 'numeric',
    month: 'numeric',
    day: 'numeric',
    hour: 'numeric',
    minute: '2-digit',
  }).formatToParts(at)
  const of = (type: Intl.DateTimeFormatPartTypes): string => said.find((part) => part.type === type)?.value ?? ''
  return new RegExp(
    `Small model, ${of('month')}/${of('day')}/${of('year')}.*Printed ${of('hour')}:${of('minute')} ${of('dayPeriod')}`,
  )
}

it('T14 S12 prints the day and time in a worksheet header and footer, in the time zone of the workspace [cap:SH-80]', async () => {
  const at = new Date(),
    its = await realOffice({ now: () => at })
  try {
    const { boss } = await company(its.office, 'acme')
    for (const zone of ['UTC', 'Asia/Singapore', 'America/New_York']) {
      const place = good(await its.office.settings.addWorkspace(boss.key, zone.replace('/', ' '), zone)).id,
        id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Model', in: place }))
      await boss.edit(id, [
        { edit: 'setCells', at: 'Sheet1!A1', values: [['Total', 12]] },
        { edit: 'setPageSetup', sheet: 'Sheet1', header: 'Small model, {date}', footer: 'Printed {time}' },
      ])
      const print = async () => bytesAt(await boss.do('download', { id, format: 'pdf' })),
        first = await print()
      expect(wordsOf(first)).toMatch(inWords(at, zone))
      expect(await print()).toEqual(first)
    }
  } finally {
    await its.close()
  }
}, 180_000)
