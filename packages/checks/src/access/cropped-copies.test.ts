import { Buffer } from 'node:buffer'
import { crc32, deflateSync } from 'node:zlib'
import { OfficePackage, unpackFiles } from '@office/ooxml'
import { picturePainter } from '@office/server'
import { expect, it } from 'vitest'
import { documentWith } from '../documents/tracked-document.ts'
import { company, emailOf, idIn, joins } from '../server/test-office.ts'
import { bytesAt, sends, sharesWith } from './marked-files.ts'
import { fontFolder, realOffice } from './office-with-real-files.ts'

const side = 64,
  main = 'word/document.xml',
  drawn = 'http://schemas.openxmlformats.org/drawingml/2006'
function chunk(name: string, data: Uint8Array): Uint8Array {
  const body = Buffer.concat([Buffer.from(name, 'latin1'), data]),
    size = Buffer.alloc(4),
    sum = Buffer.alloc(4)
  size.writeUInt32BE(data.length)
  sum.writeUInt32BE(crc32(body))
  return Buffer.concat([size, body, sum])
}
function halfRedHalfBlue(): Uint8Array {
  const head = Buffer.alloc(13),
    row = [0, ...Array.from({ length: side }, (_, x) => (x < side / 2 ? [255, 0, 0] : [0, 0, 255])).flat()]
  head.writeUInt32BE(side, 0)
  head.writeUInt32BE(side, 4)
  head.set([8, 2, 0, 0, 0], 8)
  return Buffer.concat([
    Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]),
    chunk('IHDR', head),
    chunk('IDAT', deflateSync(Buffer.concat(Array.from({ length: side }, () => Buffer.from(row))))),
    chunk('IEND', Buffer.alloc(0)),
  ])
}
function croppedFile(picture: Uint8Array): Uint8Array {
  const pack = OfficePackage.open(
    documentWith(
      `<w:p><w:r><w:drawing><wp:inline xmlns:wp="${drawn}/wordprocessingDrawing"><wp:extent cx="1270000" cy="1270000"/><wp:docPr id="7" name="P"/><a:graphic xmlns:a="${drawn}/main"><a:graphicData uri="${drawn}/picture"><pic:pic xmlns:pic="${drawn}/picture"><pic:nvPicPr><pic:cNvPr id="7" name="P"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdP"/><a:srcRect r="50000"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:prstGeom prst="rect"/></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`,
    ),
  )
  pack.setBytes('word/media/image1.png', picture, 'image/png')
  pack.setRelations(main, [
    ...pack.relations(main),
    {
      id: 'rIdP',
      type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
      target: 'word/media/image1.png',
      external: false,
    },
  ])
  return pack.save()
}
const holds = {
  odt: (copy: Buffer, picture: Buffer) =>
    [...unpackFiles(copy)].some(([path, bytes]) => path.startsWith('Pictures/') && picture.equals(bytes)),
  rtf: (copy: Buffer, picture: Buffer) => copy.includes(picture.toString('hex')),
  html: (copy: Buffer, picture: Buffer) => copy.includes(picture.toString('base64')),
  doc: (copy: Buffer, picture: Buffer) => copy.includes(picture),
}

it('P08 P11 shows the kept part of a cropped picture, and never the rest, in document copies of owner and viewer [cap:DO-69] [cap:DO-70] [cap:DO-71]', async () => {
  const its = await realOffice()
  try {
    const acme = await company(its.office, 'acme'),
      { boss } = acme,
      viewer = await joins(its.office, acme, 'viewer'),
      whole = halfRedHalfBlue(),
      painter = await picturePainter(fontFolder),
      kept = Buffer.from((await painter.cut?.(whole, { left: 0, top: 0, right: 0.5, bottom: 0 })) ?? [])
    expect(kept.length).toBeGreaterThan(0)
    const id = idIn(
      await boss.do('create', {
        type: 'document',
        title: 'Cropped',
        from: await sends(boss, 'Cropped.docx', croppedFile(whole)),
      }),
    )
    await sharesWith(boss, id, emailOf(acme, 'viewer'), 'viewer')
    const asked = [
      [boss, 'owner', ['odt', 'rtf', 'html']],
      [viewer, 'viewer', ['odt', 'rtf', 'html', 'doc']],
    ] as const
    for (const [who, role, formats] of asked)
      for (const format of formats) {
        const copy = Buffer.from(await bytesAt(await who.do('download', { id, format })))
        expect([role, format, holds[format](copy, kept), holds[format](copy, Buffer.from(whole))]).toEqual([
          role,
          format,
          true,
          false,
        ])
      }
  } finally {
    await its.close()
  }
}, 120_000)
