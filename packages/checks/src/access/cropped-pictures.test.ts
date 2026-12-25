import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { crc32, deflateSync } from 'node:zlib'
import { bytesOfText, OfficePackage, textOfBytes, unpackFiles } from '@office/ooxml'
import { picturePainter } from '@office/server'
import { documentWith } from '../documents/tracked-document.ts'
import { company, whomOf, idIn, joins, numberIn, type Caller, type Company } from '../server/test-office.ts'
import { everyTextIn } from './added-parts.ts'
import { goesLive } from '../server/live-person.ts'
import { bytesAt, sends, sharesWith } from './marked-files.ts'
import { fontFolder, realOffice, type RealOffice } from './office-with-real-files.ts'

const chunk = (name: string, data: Uint8Array): Uint8Array => {
  const body = Buffer.concat([Buffer.from(name, 'latin1'), data]),
    size = Buffer.alloc(4),
    sum = Buffer.alloc(4)
  size.writeUInt32BE(data.length)
  sum.writeUInt32BE(crc32(body))
  return Buffer.concat([size, body, sum])
}
const side = 64,
  secret = 'qxtakenatzv',
  hiddenWord = 'qxlayerzv',
  pathWord = 'qxfoldernamezv'
function halfRedHalfBlue(): Uint8Array {
  const head = Buffer.alloc(13),
    rows = Buffer.concat(
      Array.from({ length: side }, () =>
        Buffer.concat([
          Buffer.from([0]),
          ...Array.from({ length: side }, (_, x) => Buffer.from(x < side / 2 ? [255, 0, 0] : [0, 0, 255])),
        ]),
      ),
    )
  head.writeUInt32BE(side, 0)
  head.writeUInt32BE(side, 4)
  head.set([8, 2, 0, 0, 0], 8)
  return Buffer.concat([
    Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]),
    chunk('IHDR', head),
    chunk('tEXt', Buffer.from(`Author\0${secret}`)),
    chunk('IDAT', deflateSync(rows)),
    chunk('IEND', Buffer.alloc(0)),
    Buffer.from(secret),
  ])
}
const cut = '<a:srcRect r="50000"/>',
  sameCut = '<a:srcRect r="50%"/>',
  about = (id: number, more = ''): string =>
    `id="${id}" name="C:\\deals\\${pathWord}.png" descr="${pathWord}.png"${more}`
const a = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"',
  r = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const look = (kind: string): string =>
  `<${kind}:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="1270000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></${kind}:spPr>`
const picture = (kind: string, id: number, more = '', crop = cut): string =>
  `<${kind}:pic><${kind}:nvPicPr><${kind}:cNvPr ${about(id, more)}/><${kind}:cNvPicPr/>${kind === 'p' ? '<p:nvPr/>' : ''}</${kind}:nvPicPr><${kind}:blipFill><a:blip r:embed="rIdP"/>${crop}<a:stretch><a:fillRect/></a:stretch></${kind}:blipFill>${look(kind)}</${kind}:pic>`
const drawn = (id: number, more = '', crop = cut): string =>
  `<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="1270000" cy="1270000"/><wp:docPr ${about(id, more)}/><a:graphic ${a}><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">${picture('pic', id, '', crop).replace('<pic:pic>', `<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" ${r}>`)}</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`
const put = (pack: OfficePackage, path: string, change: (text: string) => string): void => {
  const bytes = pack.bytes(path)
  if (bytes === undefined) throw new Error(`There is no ${path}`)
  pack.setBytes(path, bytesOfText(change(textOfBytes(bytes))))
}
function withPicture(pack: OfficePackage, folder: string, part: string): void {
  pack.setBytes(`${folder}/media/image1.png`, halfRedHalfBlue(), 'image/png')
  pack.setRelations(part, [
    ...pack.relations(part),
    {
      id: 'rIdP',
      type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
      target: `${folder}/media/image1.png`,
      external: false,
    },
  ])
}
const pictures = (bytes: Uint8Array): readonly Uint8Array[] =>
  [...unpackFiles(bytes).values()].filter((b) => (b[0] === 137 && b[1] === 80) || (b[0] === 0xff && b[1] === 0xd8))

describe('a picture from which somebody cut something away', () => {
  let its: RealOffice, acme: Company, vic: Caller, files: Readonly<Record<'document' | 'deck' | 'spreadsheet', string>>
  const redOnly = async (bytes: Uint8Array): Promise<boolean> => {
    const painter = await picturePainter(fontFolder),
      right = await painter.cut?.(bytes, { left: 0.6, top: 0, right: 0, bottom: 0 })
    return (
      right !== undefined &&
      Buffer.from(right).equals(
        Buffer.from((await painter.cut?.(redSquare(), { left: 0.6, top: 0, right: 0, bottom: 0 })) ?? []),
      )
    )
  }
  const redSquare = (): Uint8Array => {
    const head = Buffer.alloc(13)
    head.writeUInt32BE(side / 2, 0)
    head.writeUInt32BE(side, 4)
    head.set([8, 2, 0, 0, 0], 8)
    return Buffer.concat([
      Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]),
      chunk('IHDR', head),
      chunk(
        'IDAT',
        deflateSync(
          Buffer.concat(
            Array.from({ length: side }, () =>
              Buffer.concat([Buffer.from([0]), ...Array.from({ length: side / 2 }, () => Buffer.from([255, 0, 0]))]),
            ),
          ),
        ),
      ),
      chunk('IEND', Buffer.alloc(0)),
    ])
  }
  beforeAll(async () => {
    its = await realOffice()
    acme = await company(its.office, 'acme')
    vic = await joins(its.office, acme, 'vic')
    const { boss } = acme,
      paper = OfficePackage.open(
        documentWith(
          `<w:p><w:r><w:t>Before</w:t></w:r></w:p>${drawn(7)}${drawn(9, '', sameCut)}${drawn(8, ` hidden="1" title="${hiddenWord}"`)}`,
        ),
      )
    withPicture(paper, 'word', 'word/document.xml')
    const blankDeck = idIn(await boss.do('create', { type: 'deck', title: 'plain' }))
    await boss.edit(blankDeck, [{ edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'One' }])
    const slides = OfficePackage.open(await bytesAt(await boss.do('download', { id: blankDeck, format: 'office' }))),
      slide = slides.paths.find((p) => /^ppt\/slides\/[^/]+\.xml$/.test(p)) ?? ''
    withPicture(slides, 'ppt', slide)
    put(slides, slide, (text) =>
      text.replace(
        '</p:spTree>',
        `${picture('p', 70)}${picture('p', 73, '', sameCut)}${picture('p', 71, ' hidden="1"')}<p:sp><p:nvSpPr><p:cNvPr id="72" name="Note" hidden="1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>${look('p')}<p:txBody><a:bodyPr/><a:p><a:r><a:t>${hiddenWord}</a:t></a:r></a:p></p:txBody></p:sp></p:spTree>`,
      ),
    )
    const blankBook = idIn(await boss.do('create', { type: 'spreadsheet', title: 'plain' }))
    await boss.edit(blankBook, [
      { edit: 'setCells', at: 'Sheet1!A1', values: [['x', 1]] },
      { edit: 'addChart', on: 'Sheet1!D4', kind: 'column', title: 'T', data: { range: 'A1:B1' } },
    ])
    const book = OfficePackage.open(await bytesAt(await boss.do('download', { id: blankBook, format: 'office' }))),
      drawing = book.paths.find((p) => /^xl\/drawings\/drawing\d+\.xml$/.test(p)) ?? ''
    withPicture(book, 'xl', drawing)
    const anchored = (inside: string): string =>
      `<xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="1270000" cy="1270000"/>${inside.replaceAll('r:embed', `${r} r:embed`)}<xdr:clientData/></xdr:oneCellAnchor>`
    put(book, drawing, (text) =>
      text.replace(
        '</xdr:wsDr>',
        `${anchored(picture('xdr', 70))}${anchored(picture('xdr', 73, '', sameCut))}${anchored(picture('xdr', 71, ' hidden="1"'))}</xdr:wsDr>`,
      ),
    )
    const made = async (type: string, name: string, pack: OfficePackage): Promise<string> => {
      const id = idIn(
        await boss.do('create', { type, title: type, asNew: true, from: await sends(boss, name, pack.save()) }),
      )
      await sharesWith(boss, id, whomOf(acme, 'vic'), 'viewer')
      return id
    }
    files = {
      document: await made('document', 'a.docx', paper),
      deck: await made('deck', 'a.pptx', slides),
      spreadsheet: await made('spreadsheet', 'a.xlsx', book),
    }
  }, 400_000)
  afterAll(async () => {
    await its.close()
  })
  const opens = async (who: Caller, id: string): Promise<Uint8Array> =>
    new Uint8Array(await (await fetch(`${its.origin}/v1/files/${id}/snapshot`, { headers: who.shows })).arrayBuffer())

  it('P08 is really cut in the clean file, keeps no hidden layer, no name of a file and nothing that the camera wrote', async () => {
    for (const [type, id] of Object.entries(files)) {
      const full = await bytesAt(await acme.boss.do('download', { id, format: 'office' })),
        clean = await bytesAt(await vic.do('download', { id, format: 'office' })),
        text = everyTextIn(clean)
      expect([type, pictures(full).length > 0, everyTextIn(full).includes(secret)]).toEqual([type, true, true])
      expect([type, pictures(clean).length]).toEqual([type, 1])
      for (const p of pictures(clean)) expect([type, await redOnly(p)]).toEqual([type, true])
      for (const word of [secret, hiddenWord, pathWord])
        expect([type, word, text.includes(word)]).toEqual([type, word, false])
    }
  }, 60_000)
  it('P11 is really cut in what the browser of a viewer gets, and in a PDF', async () => {
    for (const [type, id] of Object.entries(files)) {
      const all = await opens(vic, id),
        text = everyTextIn(all)
      expect([type, pictures(all).length]).toEqual([type, 1])
      for (const p of pictures(all)) expect([type, await redOnly(p)]).toEqual([type, true])
      for (const word of [secret, hiddenWord, pathWord])
        expect([type, word, text.includes(word)]).toEqual([type, word, false])
      const pdf = Buffer.from(await bytesAt(await acme.boss.do('download', { id, format: 'pdf' }))).toString('latin1'),
        widths = [...pdf.matchAll(/\/Subtype \/Image[^>]*?\/Width (\d+)/g)].map((m) => Number(m[1]))
      expect([type, widths.length > 0, widths.filter((w) => w > side / 2)]).toEqual([type, true, []])
      expect([type, pdf.includes(secret)]).toEqual([type, false])
    }
  }, 60_000)
  it('P08 gives a copy that a viewer makes no more than the viewer saw', async () => {
    for (const [type, id] of Object.entries(files)) {
      const copy = idIn(await vic.do('create', { type, title: 'Mine', from: id })),
        bytes = await bytesAt(await vic.do('download', { id: copy, format: 'office' }))
      for (const p of pictures(bytes)) expect([type, await redOnly(p)]).toEqual([type, true])
      for (const word of [secret, hiddenWord, pathWord])
        expect([type, word, everyTextIn(bytes).includes(word)]).toEqual([type, word, false])
    }
  }, 60_000)
  it('P11 tells a viewer nothing of a layer that is switched off when they read or search', async () => {
    for (const id of Object.values(files))
      for (const what of ['content', 'outline', 'trace']) {
        const said = JSON.stringify(await vic.send('fetch', { id, what }))
        expect([what, said.includes(hiddenWord), said.includes(pathWord)]).toEqual([what, false, false])
      }
    expect(JSON.stringify(await acme.boss.read(files.deck))).toContain(hiddenWord)

    const found = async (who: Caller): Promise<unknown> => (await who.do('search', { query: hiddenWord }))['results']
    await expect.poll(() => found(acme.boss), { timeout: 10_000 }).toHaveLength(1)
    expect(await found(vic)).toEqual([])
  })
  it('P11 does not send a viewer what somebody types into a layer that is switched off', async () => {
    const { boss } = acme,
      id = files.deck,
      live = goesLive(its.office, vic, id),
      editor = goesLive(its.office, boss, id)
    await live.next('welcome')
    await editor.next('welcome')
    await boss.edit(id, [{ edit: 'setText', at: 'Slide 1/Note', text: 'qxlatelyzv' }])
    await expect.poll(() => JSON.stringify(editor.heard)).toContain('qxlatelyzv')
    await boss.edit(id, [{ edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'qxseenzv' }])
    await expect.poll(() => /qxseenzv|"closed"/.test(JSON.stringify(live.heard)), { timeout: 20_000 }).toBe(true)
    expect(JSON.stringify(live.heard)).not.toContain('qxlatelyzv')
  })
  it('P12 goes into another deck cut to what is shown, unless everybody there may edit the first deck', async () => {
    const { boss } = acme,
      copies = async (
        who: Caller,
        partner?: string,
      ): Promise<{ readonly said: string; readonly bytes: Uint8Array }> => {
        const to = idIn(await who.do('create', { type: 'deck', title: 'Taking' }))
        if (partner !== undefined) await sharesWith(who, to, partner, 'editor')
        const said = JSON.stringify(
          await who.edit(to, [
            {
              edit: 'duplicateSlide',
              slide: 'Slide 1',
              from: { artifact: files.deck, revision: numberIn(await who.read(files.deck)) },
            },
          ]),
        )
        return { said, bytes: await bytesAt(await who.do('download', { id: to, format: 'office' })) }
      }
    const alone = await copies(boss),
      together = await copies(boss, whomOf(acme, 'vic')),
      viewer = await copies(vic)
    expect([everyTextIn(alone.bytes).includes(secret), alone.said.includes('cut off')]).toEqual([true, false])
    expect(together.said).toContain('Cropped pictures came along without the part that was cut off')
    for (const { bytes } of [together, viewer]) {
      expect(pictures(bytes)).toHaveLength(1)
      for (const p of pictures(bytes)) expect(await redOnly(p)).toBe(true)
      for (const word of [secret, hiddenWord, pathWord])
        expect([word, everyTextIn(bytes).includes(word)]).toEqual([word, false])
    }
  }, 120_000)
})
