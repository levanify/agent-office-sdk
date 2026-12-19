import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { bytesOfText, checkPackage, OfficePackage, textOfBytes } from '@office/ooxml'
import { isRefusal } from '@office/core'
import { joinedTypes, type Served } from '@office/server'
import { fontFolder, realOffice, type RealOffice } from '../access/office-with-real-files.ts'
import { bytesAt, sends } from '../access/marked-files.ts'
import { company, idIn, type Company } from './test-office.ts'

const inside: Readonly<Record<string, RegExp>> = { spreadsheet: /^xl\/worksheets\/sheet1\.xml$/, deck: /^ppt\/presentation\.xml$/, document: /^word\/document\.xml$/ }, ending: Readonly<Record<string, string>> = { spreadsheet: 'xlsx', deck: 'pptx', document: 'docx' }
function damaged(bytes: Uint8Array, type: string): Uint8Array {
  const pack = OfficePackage.open(bytes), path = pack.paths.find((p) => inside[type]?.test(p)) ?? '', text = textOfBytes(pack.bytes(path) ?? new Uint8Array())
  pack.setBytes(path, bytesOfText(text.replace(/(<(?:\w+:)?(?:worksheet|presentation|document)\b[^>]*>)/, (root: string) => `${root}<${root.slice(1).startsWith('p:') ? 'p:' : root.slice(1).startsWith('w:') ? 'w:' : ''}qxwrongzv/>`)))
  return pack.save(1)
}
const firstEdit: Readonly<Record<string, readonly Readonly<Record<string, unknown>>[]>> = {
  spreadsheet: [{ edit: 'setCells', at: 'Sheet1!A1', values: [['qxcellzv']] }], deck: [{ edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'qxslidezv' }], document: [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'qxwordszv' }] }],
}
const breaks = { now: false }
const breaking = (type: Served): Served => ({ ...type, open: (snapshot) => {
  const file = type.open(snapshot)
  return { ...file, writeOffice: (how) => { const made = file.writeOffice(how); return isRefusal(made) || !breaks.now || file.save().length === snapshot.length ? made : { ...made, bytes: damaged(made.bytes, type.name) } } }
} })

describe('a file with a new fault never reaches a customer', () => {
  let its: RealOffice, acme: Company
  beforeAll(async () => { its = await realOffice({ types: (await joinedTypes(fontFolder)).map(breaking) }); acme = await company(its.office, 'acme') }, 60_000)
  afterAll(async () => { await its.close() })
  it.each(['spreadsheet', 'deck', 'document'])('F09 refuses it, and the log names the rule and the part of the %s, and no content', async (type) => {
    const { boss } = acme, id = idIn(await boss.do('create', { type, title: 'qxtitlezv' }))
    await boss.edit(id, firstEdit[type] ?? [])
    expect(checkPackage(OfficePackage.open(await bytesAt(await boss.do('download', { id, format: 'office' }))))).toEqual([])
    const before = its.noted.length
    breaks.now = true
    const answer = await boss.send('download', { id, format: 'office' })
    breaks.now = false
    expect(isRefusal(answer) ? [answer.refused, answer.message] : answer).toEqual(['unsupported', expect.stringContaining('We have been told')])
    const noted = its.noted.slice(before).map((e) => (e instanceof Error ? e.message : String(e)))
    expect(noted).toEqual([expect.stringContaining('unknown element')])
    expect(noted[0]).toMatch(new RegExp(`${id}.*(?:sheet1|presentation|document)\\.xml`))
    expect(noted[0]?.replace(id, '')).not.toMatch(/qx/)
  }, 60_000)
  it.each(['spreadsheet', 'deck', 'document'])('F07 gives back a %s with the faults that it came with', async (type) => {
    const { boss } = acme, plain = idIn(await boss.do('create', { type, title: 'plain' }))
    const came = damaged(await bytesAt(await boss.do('download', { id: plain, format: 'office' })), type), id = idIn(await boss.do('create', { type, title: 'came', asNew: true, from: await sends(boss, `came.${ending[type] ?? ''}`, came) })), before = its.noted.length
    await boss.edit(id, firstEdit[type] ?? [])
    expect((await bytesAt(await boss.do('download', { id, format: 'office' }))).length).toBeGreaterThan(1_000)
    expect(its.noted.slice(before)).toEqual([])
  }, 60_000)
})
