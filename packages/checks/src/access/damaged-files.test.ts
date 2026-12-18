import { afterAll, beforeAll, beforeEach, describe, expect, it } from 'vitest'
import { isRefusal } from '@office/core'
import { bytesOfText, OfficePackage, textOfBytes } from '@office/ooxml'
import { documentWith } from '../documents/tracked-document.ts'
import { company, idIn, type Company } from '../server/test-office.ts'
import { bytesAt, sends } from './marked-files.ts'
import { realOffice, type RealOffice } from './office-with-real-files.ts'

const types = { xlsx: 'spreadsheet', pptx: 'deck', docx: 'document' } as const
type Ending = keyof typeof types
const damages: Readonly<Record<string, (text: string) => string>> = {
  'is empty': () => '', 'ends in the middle': (text) => text.slice(0, text.length / 2), 'lacks its last sign': (text) => text.trimEnd().slice(0, -1), 'has a quote that never ends': (text) => text.replace(/="[^"]*"(?=[^"]*$)/, '="x'), 'holds something else': () => '<?xml version="1.0"?><other/>',
}
describe('Office files with one damaged part', () => {
  let its: RealOffice, acme: Company, good: Readonly<Record<Ending, Uint8Array>>
  beforeAll(async () => {
    its = await realOffice(); acme = await company(its.office, 'acme')
    const { boss } = acme, book = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Book' })), deck = idIn(await boss.do('create', { type: 'deck', title: 'Deck' }))
    await boss.edit(book, [{ edit: 'setCells', at: 'Sheet1!A1', values: [['One', 1, '=B1*2']] }, { edit: 'addComment', at: 'Sheet1!A1', text: 'Look' }, { edit: 'setStyle', range: 'Sheet1!A1', font: { bold: true } }])
    await boss.edit(deck, [{ edit: 'addSlide', layout: 'Title and Content', where: 'end', title: 'One', texts: ['Two'], notes: 'Three' }])
    const office = async (id: string): Promise<Uint8Array> => bytesAt(await boss.do('download', { id, format: 'office' }))
    good = { xlsx: await office(book), pptx: await office(deck), docx: documentWith('<w:p><w:r><w:t>One</w:t></w:r></w:p>') }
  }, 600_000)
  beforeEach(() => { its.clock.passes(61_000) })
  afterAll(async () => { await its.close() })

  it.each(['xlsx', 'pptx', 'docx'] as const)('V11 refuses an %s with a damaged part in plain words, or opens the rest and goes on working', async (ending) => {
    const { boss } = acme, wrong: string[] = []
    for (const path of OfficePackage.open(good[ending]).paths.filter((p) => /\.(xml|rels)$/.test(p) && !/slideLayout([2-9]|\d\d)\.xml/.test(p))) for (const [what, damage] of Object.entries(damages)) {
      its.clock.passes(5_000)
      const pack = OfficePackage.open(good[ending]), from = performance.now()
      pack.setBytes(path, bytesOfText(damage(textOfBytes(pack.bytes(path) ?? new Uint8Array()))))
      const report = (problem: unknown): void => { wrong.push(`${path} ${what}: ${problem instanceof Error ? problem.message : JSON.stringify(problem)}`.slice(0, 200)) }
      try {
        const made = await boss.send('create', { type: types[ending], title: 'Odd', asNew: true, from: await sends(boss, `odd.${ending}`, pack.save(0)), changeId: boss.changeId() })
        if (performance.now() - from > 10_000) report('slow')
        if (isRefusal(made)) { if (made.refused !== 'invalid' || /undefined|null|is not a function/.test(made.message)) report(made); continue }
        const id = idIn(made)
        for (const [name, input] of [['fetch', { what: 'outline' }], ['fetch', { what: 'content' }], ['fetch', { what: 'picture' }], ['download', { format: 'office' }], ['download', { format: 'office', numbersOnly: true }]] as const) {
          const answer = await boss.send(name, { id, ...input })
          if (isRefusal(answer) && answer.refused !== 'invalid') report([name, answer])
        }
      } catch (error) { report(error) }
    }
    expect([...wrong, ...its.noted.map(String)]).toEqual([])
  }, 400_000)
})
