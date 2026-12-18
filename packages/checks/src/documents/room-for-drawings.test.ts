import { readFile } from 'node:fs/promises'
import { documentPages, readDocument, type DocumentPages } from '@office/doc'
import { loadFonts, type FontBook } from '@office/draw'
import { beforeAll, describe, expect, it } from 'vitest'
import { documentWith } from './tracked-document.ts'

const fontFolder = new URL('../../../draw/fonts/', import.meta.url), wps = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape', wp = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing', a = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const points = 12_700, height = 12, line = `<w:spacing w:before="0" w:after="0" w:line="${height * 20}" w:lineRule="exact"/>`
const shape = (number: number, top: number, tall: number): string => `<w:r><w:drawing><wp:anchor xmlns:wp="${wp}" distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="${number}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>${top * points}</wp:posOffset></wp:positionV><wp:extent cx="${300 * points}" cy="${tall * points}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapTopAndBottom/><wp:docPr id="${number}" name="Shape ${number}"/><wp:cNvGraphicFramePr/><a:graphic xmlns:a="${a}"><a:graphicData uri="${wps}"><wps:wsp xmlns:wps="${wps}"><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${300 * points}" cy="${tall * points}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`
const p = (lines: number, shapes = ''): string => `<w:p><w:pPr>${line}</w:pPr>${shapes}${Array.from({ length: lines }, (_, i) => `<w:r>${i === 0 ? '' : '<w:br/>'}<w:t>Words</w:t></w:r>`).join('')}</w:p>`
const row = `<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="400" w:hRule="exact"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${p(1)}</w:tc></w:tr></w:tbl>`

describe('drawings that text goes above and below of', () => {
  let fonts: FontBook
  beforeAll(async () => { fonts = await loadFonts((file) => readFile(new URL(file, fontFolder))) })
  const pagesOf = (body: string): DocumentPages => documentPages(readDocument(documentWith(body), 'Room').doc, fonts)
  const seats = (all: DocumentPages, page = 0): { readonly lines: readonly number[]; readonly drawings: readonly number[] } => {
    const lines = all.linesOn(page), start = Math.min(...lines.map((l) => l.top), ...all.drawingsOn(page).map((d) => d.frame.y))
    return { lines: lines.map((l) => Math.round(l.top - start)), drawings: all.drawingsOn(page).map((d) => Math.round(d.frame.y - start)) }
  }

  it('W01 puts the drawing where its paragraph begins and the words under it, also at the top of a page', () => {
    expect(seats(pagesOf(`${p(1)}${p(2, shape(1, 0, 100))}${p(1)}`))).toEqual({ lines: [0, 112, 124, 136], drawings: [12] })
    expect(seats(pagesOf(`${p(2, shape(1, 0, 100))}${p(1)}`))).toEqual({ lines: [100, 112, 124], drawings: [0] })
  })
  it('W01 puts the words under two drawings that lie one under the other', () => {
    expect(seats(pagesOf(`${p(1, `${shape(1, 0, 100)}${shape(2, 105, 50)}`)}${p(1)}`))).toEqual({ lines: [155, 167], drawings: [0, 105] })
  })
  it('W01 goes on under a drawing that lies lower than the first lines, in its own paragraph, in later ones and in a table', () => {
    expect(seats(pagesOf(p(4, shape(1, 30, 100))))).toEqual({ lines: [0, 12, 130, 142], drawings: [30] })
    expect(seats(pagesOf(`${p(1, shape(1, 30, 100))}${p(3)}${p(1)}`))).toEqual({ lines: [0, 12, 130, 142, 154], drawings: [30] })
    expect(seats(pagesOf(`${p(1, `${shape(1, 20, 30)}${shape(2, 70, 30)}`)}${p(1)}${p(2)}`))).toEqual({ lines: [0, 50, 100, 112], drawings: [20, 70] })
    expect(seats(pagesOf(`${p(1, shape(1, 20, 100))}${row}`)).lines).toEqual([0, 120])
  })
  it('W04 takes the drawing and its words to the next page together', () => {
    const all = pagesOf(`${Array.from({ length: 50 }, () => p(1)).join('')}${p(1, shape(1, 0, 200))}`)
    expect([all.count, all.drawingsOn(0).length, seats(all, 1)]).toEqual([2, 0, { lines: [200], drawings: [0] }])
  })
})
