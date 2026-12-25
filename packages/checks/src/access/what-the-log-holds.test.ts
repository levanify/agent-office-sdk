import { readdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { inspect } from 'node:util'
import { deflateRawSync } from 'node:zlib'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Browser } from '../server/browser.ts'
import { goesLive } from '../server/live-person.ts'
import { agentOf, company, idIn, type Company } from '../server/test-office.ts'
import { realOffice, type RealOffice } from './office-with-real-files.ts'

const secret = /qx\w+zv|ow_\w{16,}|Bearer|uk_\w+|ek_\w+/i
describe('what the server writes down about its own failures', () => {
  let its: RealOffice, acme: Company
  beforeAll(async () => {
    its = await realOffice()
    acme = await company(its.office, 'acme')
  }, 60_000)
  afterAll(async () => {
    await its.close()
  })
  const spoil = async (how: (bytes: Uint8Array) => Uint8Array): Promise<void> => {
    for (const one of await readdir(its.place.folder, { recursive: true, withFileTypes: true }))
      if (one.isFile()) {
        const at = join(one.parentPath, one.name)
        await writeFile(at, how(await readFile(at)))
      }
  }
  it.each([
    ['cut in half', (bytes: Uint8Array): Uint8Array => bytes.subarray(0, bytes.length / 2)],
    ['replaced by a text', (): Uint8Array => new TextEncoder().encode('{"cells":"qxinsidezv"')],
    ['empty', (): Uint8Array => new Uint8Array()],
  ])(
    'V11 holds no content and no key when saved files are %s',
    async (_name, how) => {
      const { boss } = acme,
        agent = await agentOf(boss),
        before = its.noted.length,
        web = new Browser(its.origin),
        files: string[] = []
      for (const [type, edits] of [
        [
          'spreadsheet',
          [
            { edit: 'renameSheet', sheet: 'Sheet1', name: 'qxsheetzv' },
            { edit: 'setCells', at: 'qxsheetzv!A1', values: [['qxcellzv', '=LEN("qxformulazv")']] },
          ],
        ],
        ['deck', [{ edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'qxslidezv' }]],
        ['document', [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'qxparagraphzv' }] }]],
      ] as const) {
        const id = idIn(await boss.do('create', { type, title: 'qxtitlezv' }))
        await boss.edit(id, edits)
        files.push(id)
      }
      await its.office.care.run()
      await spoil(how)
      await its.place.database.ask('update change set recorded = $1 where revision = 2', [
        deflateRawSync(
          JSON.stringify({
            edits: [{ edit: 'qxeditzv', version: 1, recorded: { text: 'qxrecordedzv' } }],
            touches: 'qxtoucheszv',
          }),
        ),
      ])
      const second = its.office,
        answers: boolean[] = []
      for (const id of files) {
        for (const [name, input] of [
          ['fetch', { id, what: 'content', revision: 1 }],
          ['restore', { id, revision: 0, baseRevision: 1 }],
          ['download', { id, format: 'pdf', revision: 1 }],
          ['download', { id, format: 'office', revision: 1 }],
          ['create', { type: 'spreadsheet', title: 'qxcopyzv', from: id }],
        ] as const) {
          const page = await web.post(
            `/v1/${name}`,
            { ...input, ...(['fetch', 'download'].includes(name) ? {} : { changeId: agent.changeId() }) },
            agent.shows,
          )
          answers.push(page.status >= 500)
          if (page.status >= 500) expect(page.text).not.toMatch(secret)
        }
        goesLive(second, boss, id, 0).leave()
      }
      await second.care.run()
      const noted = its.noted.slice(before).map((error) => inspect(error, { depth: 8, maxStringLength: 5_000 }))
      expect(answers).toContain(true)
      expect(noted.length).toBeGreaterThan(0)
      expect(noted.filter((line) => secret.test(line)).map((line) => line.slice(0, 600))).toEqual([])
    },
    60_000,
  )
})
