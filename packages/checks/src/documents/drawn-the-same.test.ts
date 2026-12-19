import { readFileSync } from 'node:fs'
import { loadFonts, type FontBook } from '@office/draw'
import { documentPages, openSnapshot, snapshotFor, type DocReader } from '@office/doc'
import { beforeAll, describe, expect, it } from 'vitest'
import { cell, from, p, row, run, table } from './document-xml.ts'

const section = (about: string): string => `<w:p><w:pPr><w:sectPr>${about}<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="300" w:footer="300" w:gutter="0"/></w:sectPr></w:pPr></w:p>`
const a = 'http://schemas.openxmlformats.org/drawingml/2006/main', office = 'http://schemas.microsoft.com/office/word/2010'
const drawing = (uri: string, inside: string): string => `<w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="1270000" cy="635000"/><wp:docPr id="5" name="One"/><a:graphic xmlns:a="${a}"><a:graphicData uri="${uri}">${inside}</a:graphicData></a:graphic></wp:inline></w:drawing>`
const shape = (colour: string): string => `<wps:wsp xmlns:wps="${office}/wordprocessingShape"><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="635000" cy="635000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill>${colour}</a:solidFill></wps:spPr><wps:bodyPr/></wps:wsp>`
const red = '<a:srgbClr val="FF0000"/>', filled = drawing(`${office}/wordprocessingShape`, shape(red)), canvas = drawing(`${office}/wordprocessingCanvas`, `<wpc:wpc xmlns:wpc="${office}/wordprocessingCanvas"><wpc:bg/><wpc:whole/>${shape(red)}</wpc:wpc>`)
const either = (choice: string, fallback: string): string => `<w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="wps" xmlns:wps="${office}/wordprocessingShape">${choice}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent></w:r>`
const old = '<w:pict><v:rect xmlns:v="urn:schemas-microsoft-com:vml" style="width:80pt;height:40pt"/></w:pict>', lines = (n: number): string => Array.from({ length: n }, (_, i) => p(run(`Line ${i}`))).join('')

describe('what a viewer sees of a document', () => {
  let fonts: FontBook
  beforeAll(async () => { fonts = await loadFonts(async (file) => new Uint8Array(readFileSync(new URL(`../../../draw/fonts/${file}`, import.meta.url)))) })
  const drawn = (file: DocReader): readonly string[] => { const pages = documentPages(file, fonts); return Array.from({ length: pages.count }, (_, i) => JSON.stringify(pages.page(i)?.instructions)) }
  it.each<readonly [string, string, string]>([
    ['a section that goes on in the same page', `${p(run('One'))}${section('')}${p(run('Two'))}${section('<w:type w:val="continuous"/>')}`, 'Two'],
    ['a row that may break over two pages', `${lines(48)}${table(row(cell(lines(8)), '<w:cantSplit w:val="0"/>'))}`, 'Line 7'],
    ['a row that stays whole', `${lines(48)}${table(row(cell(lines(8)), '<w:cantSplit w:val="on"/>'))}`, 'Line 7'],
    ['a canvas beside its old drawing', p(either(canvas, old)), '#FF0000'],
    ['a drawing that stands in the second place', p(either(old, filled)), '#FF0000'],
    ['an embedded file beside its newer drawing', p(either(`<w:object>${old.slice(8, -9)}</w:object>`, `<w:object>${filled}</w:object>`)), '#FF0000'],
    ['an embedded file with only a newer drawing', p(`<w:r><w:object>${filled}</w:object></w:r>`), '#FF0000'],
    ['a frame for a drawing of a kind that nobody knows', p(`<w:r>${drawing('http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas', '<lc:lockedCanvas xmlns:lc="http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas"/>')}</w:r>`), 'Drawing'],
  ])('P11 P04 is %s, drawn as it is for an editor', (_what, body, shows) => {
    const file = from(body).reader, before = drawn(file)
    expect(before.join('')).toContain(shows)
    expect(drawn(openSnapshot(snapshotFor(file, 'viewer')))).toEqual(before)
  })
})
