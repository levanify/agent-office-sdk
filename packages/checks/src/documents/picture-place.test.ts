import { readFile } from 'node:fs/promises'
import { OpenArtifact, type RawEdit } from '@office/core'
import { doc, documentPages, readDocument, saveSnapshot, writeDocument, type Doc, type DocReader } from '@office/doc'
import { loadFonts } from '@office/draw'
import { OfficePackage, textOfBytes } from '@office/ooxml'
import { describe, expect, it } from 'vitest'
import { contextFrom, did, sampleDocument, settling } from './sample-document.ts'
import { documentWith } from './tracked-document.ts'

const fontFolder = new URL('../../../draw/fonts/', import.meta.url), a = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"', wps = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape', wp = 'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"'
const floating = (across: string, extra = ''): string => `<w:p><w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="wps" xmlns:wps="${wps}"><w:drawing><wp:anchor ${wp} distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>${across}<wp:positionV relativeFrom="paragraph"><wp:posOffset>127000</wp:posOffset></wp:positionV><wp:extent cx="1270000" cy="635000"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="9" name="Box"/><wp:cNvGraphicFramePr>${extra}</wp:cNvGraphicFramePr><a:graphic ${a}><a:graphicData uri="${wps}"><wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="635000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice><mc:Fallback><w:pict/></mc:Fallback></mc:AlternateContent></w:r></w:p>`
const offset = '<wp:positionH relativeFrom="column"><wp:posOffset>254000</wp:posOffset></wp:positionH>', aligned = '<wp:positionH relativeFrom="margin"><wp:align>center</wp:align></wp:positionH>'
const open = (start: Uint8Array): OpenArtifact<DocReader, Doc> => new OpenArtifact<DocReader, Doc>(doc, start), made = (body: string): OpenArtifact<DocReader, Doc> => open(saveSnapshot(readDocument(documentWith(body), 'x').doc))
const xml = (file: OpenArtifact<DocReader, Doc>): string => textOfBytes(OfficePackage.open(writeDocument(file.reader).bytes).bytes('word/document.xml') ?? new Uint8Array())
const refusal = (file: OpenArtifact<DocReader, Doc>, edit: RawEdit): string | undefined => { const result = file.request([edit], contextFrom('q'), settling); return 'refusal' in result ? result.refusal.refused : undefined }
describe('the place and the size of pictures and shapes', () => {
  it('W01 keeps the proportions when one size is given, and can change the description alone', () => {
    const file = open(sampleDocument())
    did(file, [{ edit: 'setPosition', shapes: ['picture 1'], height: 50 }], contextFrom('q'))
    expect([...xml(file).matchAll(/cx="(\d+)" cy="(\d+)"/g)].map(([, x, y]) => [Number(x), Number(y)])).toEqual([[1_270_000, 635_000], [1_270_000, 635_000]])
    did(file, [{ edit: 'setPosition', shapes: ['picture 1'], description: 'Two & three' }], contextFrom('r'))
    expect([...xml(file).matchAll(/descr="([^"]*)"/g)].map(([, text]) => text)).toEqual(['Two &amp; three', 'Two &amp; three'])
  })
  it('W01 turns a picture, and leaves room for it in the text', async () => {
    const fonts = await loadFonts((path) => readFile(new URL(path, fontFolder))), file = open(sampleDocument())
    const room = (edit: RawEdit, start: string): number => {
      did(file, [edit], contextFrom(start))
      const all = documentPages(file.reader, fonts), page = Array.from({ length: all.count }, (_, i) => i).find((i) => all.drawingsOn(i).length > 0) ?? 0, block = all.drawingsOn(page)[0]?.block
      return all.linesOn(page).find((l) => l.block === block)?.height ?? 0
    }
    const flat = room({ edit: 'setPosition', shapes: ['picture 1'], width: 100, height: 50 }, 'q'), upright = room({ edit: 'setPosition', shapes: ['picture 1'], rotation: -270 }, 'r'), slanted = room({ edit: 'setPosition', shapes: ['picture 1'], rotation: 30 }, 's')
    expect([Math.round(upright - flat), Math.round(slanted - flat), /rot="1800000"/.test(xml(file))]).toEqual([50, 43, true])
  })
  it('W01 moves a floating shape, by a distance or to a place on the page, and drops the old copy that shows the earlier size', () => {
    const file = made(floating(offset))
    did(file, [{ edit: 'setPosition', shapes: ['picture 1'], moveX: 10, y: 100 }], contextFrom('q'))
    expect([...xml(file).matchAll(/relativeFrom="(\w+)"><wp:posOffset>(\d+)/g)].map(([, from, at]) => [from, at])).toEqual([['column', '381000'], ['page', '1270000']])
    expect(xml(file)).toContain('mc:Fallback')
    did(file, [{ edit: 'setPosition', shapes: ['picture 1'], width: 200, height: 20 }], contextFrom('r'))
    expect([xml(file).match(/cx="2540000" cy="254000"/g)?.length, xml(file).includes('mc:Fallback')]).toEqual([2, false])
  })
  it('W01 refuses to move what stands in the text, what is locked, and what has no offset to add to', () => {
    expect(refusal(open(sampleDocument()), { edit: 'setPosition', shapes: ['picture 1'], moveX: 10 })).toBe('invalid')
    expect(refusal(open(sampleDocument()), { edit: 'setPosition', shapes: ['picture 1'], width: -5 })).toBe('invalid')
    expect(refusal(open(sampleDocument()), { edit: 'setPosition', shapes: ['picture 1'] })).toBe('invalid')
    expect(refusal(made(floating(aligned)), { edit: 'setPosition', shapes: ['picture 1'], moveX: 10 })).toBe('invalid')
    expect(refusal(made(floating(aligned)), { edit: 'setPosition', shapes: ['picture 1'], x: 10 })).toBeUndefined()
    expect(refusal(made(floating(offset, `<a:graphicFrameLocks ${a} noResize="1"/>`)), { edit: 'setPosition', shapes: ['picture 1'], width: 10 })).toBe('not_allowed')
  })
})
