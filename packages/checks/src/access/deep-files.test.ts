import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { isRefusal } from '@office/core'
import { bytesOfText, OfficePackage, textOfBytes } from '@office/ooxml'
import { fileWorkers } from '@office/server'
import { documentWith } from '../documents/tracked-document.ts'
import { company, whomOf, idIn, joins, type Caller, type Company } from '../server/test-office.ts'
import { bytesAt, sends, sharesWith } from './marked-files.ts'
import { fontFolder, realOffice, type RealOffice } from './office-with-real-files.ts'

const times = (n: number, open: string, inside: string, close: string): string =>
  open.repeat(n) + inside + close.repeat(n)
const table = [
  '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>',
  '<w:p/></w:tc></w:tr></w:tbl>',
] as const
const tables = (depth: number): Uint8Array =>
  documentWith(
    `<w:p><w:r><w:t>Before</w:t></w:r></w:p>${times(Math.floor((depth - 6) / 3), table[0], '<w:p><w:r><w:t>In the middle</w:t></w:r></w:p>', table[1])}<w:p/>`,
  )
const controls = (depth: number): Uint8Array =>
  documentWith(
    times(
      Math.floor((depth - 6) / 2),
      '<w:sdt><w:sdtContent>',
      '<w:p><w:r><w:t>In the middle</w:t></w:r></w:p>',
      '</w:sdtContent></w:sdt>',
    ),
  )
const noSize =
  '<a:xfrm><a:off x="0" y="0"/><a:ext cx="9000" cy="9000"/><a:chOff x="0" y="0"/><a:chExt cx="9000" cy="9000"/></a:xfrm>'
const groups = (kind: 'p' | 'xdr', depth: number): string =>
  times(
    depth,
    `<${kind}:grpSp><${kind}:nvGrpSpPr><${kind}:cNvPr id="90" name="G"/><${kind}:cNvGrpSpPr/>${kind === 'p' ? '<p:nvPr/>' : ''}</${kind}:nvGrpSpPr><${kind}:grpSpPr>${noSize}</${kind}:grpSpPr>`,
    `<${kind}:sp><${kind}:nvSpPr><${kind}:cNvPr id="91" name="S"/><${kind}:cNvSpPr/>${kind === 'p' ? '<p:nvPr/>' : ''}</${kind}:nvSpPr><${kind}:spPr>${noSize.replace(/<a:ch.*\/>(?=<\/a:xfrm>)/, '')}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></${kind}:spPr></${kind}:sp>`,
    `</${kind}:grpSp>`,
  )
const inPart = (bytes: Uint8Array, which: RegExp, change: (text: string) => string): Uint8Array => {
  const pack = OfficePackage.open(bytes),
    path = pack.paths.find((p) => which.test(p)) ?? ''
  pack.setBytes(path, bytesOfText(change(textOfBytes(pack.bytes(path) ?? new Uint8Array()))))
  return pack.save()
}

describe.each([
  ['on the spot', false],
  ['in a worker', true],
])('files that are nested very deeply, read %s', (_name, inWorkers) => {
  const told: unknown[] = []
  let its: RealOffice, acme: Company, vic: Caller, deck: Uint8Array, book: Uint8Array
  beforeAll(async () => {
    its = await realOffice(
      inWorkers
        ? {
            workshop: fileWorkers(
              fontFolder,
              (error) => {
                told.push(error)
              },
              { secondsToStart: 300 },
            ),
          }
        : {},
    )
    acme = await company(its.office, 'acme')
    vic = await joins(its.office, acme, 'vic')
    const { boss } = acme,
      plain = idIn(await boss.do('create', { type: 'deck', title: 'plain' })),
      cells = idIn(await boss.do('create', { type: 'spreadsheet', title: 'plain' }))
    await boss.edit(plain, [{ edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'One' }])
    await boss.edit(cells, [
      { edit: 'setCells', at: 'Sheet1!A1', values: [['x', 1]] },
      { edit: 'addChart', on: 'Sheet1!D4', kind: 'column', title: 'T', data: { range: 'A1:B1' } },
    ])
    deck = await bytesAt(await boss.do('download', { id: plain, format: 'office' }))
    book = await bytesAt(await boss.do('download', { id: cells, format: 'office' }))
  }, 600_000)
  afterAll(async () => {
    await its.close()
  })
  const all = (depth: number): readonly (readonly [string, string, Uint8Array])[] => [
    ['document', 'tables.docx', tables(depth)],
    ['document', 'controls.docx', controls(depth)],
    [
      'deck',
      'groups.pptx',
      inPart(deck, /^ppt\/slides\/[^/]+\.xml$/, (t) =>
        t.replace('</p:spTree>', `${groups('p', depth - 12)}</p:spTree>`),
      ),
    ],
    [
      'spreadsheet',
      'groups.xlsx',
      inPart(book, /^xl\/drawings\/drawing\d+\.xml$/, (t) =>
        t.replace(
          '</xdr:wsDr>',
          `<xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="9000" cy="9000"/>${groups('xdr', depth - 12)}<xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>`,
        ),
      ),
    ],
    [
      'spreadsheet',
      'sheet.xlsx',
      inPart(book, /^xl\/worksheets\/sheet1\.xml$/, (t) =>
        t.replace(
          '</worksheet>',
          `<extLst><ext uri="x">${times(depth - 4, '<x>', '', '</x>')}</ext></extLst></worksheet>`,
        ),
      ),
    ],
    [
      'spreadsheet',
      'chart.xlsx',
      inPart(book, /^xl\/charts\/chart\d+\.xml$/, (t) =>
        t.replace(
          '</c:chartSpace>',
          `<c:extLst><c:ext uri="x">${times(depth - 4, '<c:x>', '', '</c:x>')}</c:ext></c:extLst></c:chartSpace>`,
        ),
      ),
    ],
  ]
  it('V11 refuses a file that is nested deeper than any program writes, with a sentence that says so', async () => {
    for (const depth of [2_000, 60_000])
      for (const [type, name, bytes] of all(depth)) {
        const answer = await acme.boss.send('create', {
          type,
          title: name,
          asNew: true,
          from: await sends(acme.boss, name, bytes),
          changeId: acme.boss.changeId(),
        })
        expect([name, depth, isRefusal(answer) ? [answer.refused, answer.message] : answer]).toEqual([
          name,
          depth,
          ['invalid', expect.stringContaining('nested deeper than any program writes')],
        ])
      }
    expect([...its.noted, ...told]).toEqual([])
  }, 600_000)
  it('V11 carries every file that it accepts through all of its work', async () => {
    for (const depth of [100, 990])
      for (const [type, name, bytes] of all(depth)) {
        const { boss } = acme,
          id = idIn(await boss.do('create', { type, title: name, asNew: true, from: await sends(boss, name, bytes) })),
          wrong: unknown[] = []
        await sharesWith(boss, id, whomOf(acme, 'vic'), 'viewer')
        for (const who of [boss, vic]) {
          for (const [action, input] of [
            ['fetch', { what: 'content' }],
            ['fetch', { what: 'outline' }],
            ['fetch', { what: 'trace' }],
            ['fetch', { what: 'picture' }],
            ['download', { format: 'office' }],
            ['download', { format: 'pdf' }],
          ] as const) {
            const answer = await who.send(action, { id, ...input })
            if (isRefusal(answer) && !answer.message.includes('trace')) wrong.push([name, depth, action, input, answer])
          }
          const copy = await fetch(`${its.origin}/v1/files/${id}/snapshot`, { headers: who.shows })
          if (copy.status !== 200) wrong.push([name, depth, 'snapshot', await copy.text()])
        }
        const at = {
          document: { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'New' }] },
          deck: { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'New' },
          spreadsheet: { edit: 'setCells', at: 'Sheet1!A2', values: [['New']] },
        }[type]
        if (at !== undefined) {
          const answer = await boss.tryEdit(id, [at])
          if (isRefusal(answer)) wrong.push([name, depth, 'edit', answer])
        }
        expect(wrong).toEqual([])
        expect([...its.noted, ...told]).toEqual([])
      }
  }, 600_000)
})
