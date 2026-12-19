import { OpenArtifact, type RawEdit } from '@office/core'
import { doc, openSnapshot, read, saveSnapshot, type Doc, type DocReader } from '@office/doc'
import { element, writeXml } from '@office/ooxml'
import { describe, expect, it } from 'vitest'
import { does, from, opened, p, rewritten, run } from './document-xml.ts'
import { contextFrom, settling, type OpenDocument } from './sample-document.ts'

const request = contextFrom('n')
const linked = (text = 'Net debt USD', at = 9): OpenDocument => { const file = from(p(run(text)) + p(run('Last'))); does(file, { edit: 'linkTo', at: 'paragraph 1', part: { from: at, to: at }, artifact: 'a_1', address: 'Model!C12' }); return file }
const words = (file: OpenDocument): readonly string[] => file.reader.blocks.map((b) => (b.kind === 'paragraph' ? file.reader.inline(b.element).text : b.kind))
const unsourced = (file: OpenDocument): string => JSON.stringify(read(file.reader, { what: 'trace', place: undefined, after: undefined, limit: 100, role: 'editor', only: 'no_source' }))
const refusal = (file: OpenDocument, edit: RawEdit): string => { const done = file.request([edit], request, settling); return 'refusal' in done ? done.refusal.message : 'it was done' }
const number = /<w:r>(?:<w:rPr>(?:(?!<\/w:rPr>).)*<\/w:rPr>)?<w:t[^>]*>48\.2<\/w:t><\/w:r>/
const holding = (text: string): string => /<w:sdt>(?:(?!<\/w:sdt>).)*office:l_(?:(?!<\/w:sdt>).)*<\/w:sdt>/.exec(text)?.[0] ?? ''
const nested = (): OpenDocument => opened(rewritten(linked(), 'word/document.xml', (text) => text.replace(number, (said) => `<w:sdt><w:sdtPr><w:alias w:val="Detail"/><w:id w:val="2"/></w:sdtPr><w:sdtContent>${said}</w:sdtContent></w:sdt>`)))
const old = (file: OpenDocument): OpenDocument => {
  const reader = openSnapshot(file.save())
  for (const link of reader.margin.links) reader.margin.putLink(link.id, { ...link, state: 'changed' })
  return new OpenArtifact<DocReader, Doc>(doc, saveSnapshot(reader))
}

describe('a linked number in a file that Word saved', () => {
  it('L01 keeps a linked number whole when another control stands inside it', () => {
    const file = nested()
    expect(words(file)[0]).toBe('Net debt 48.2USD')
    expect(refusal(file, { edit: 'setText', at: 'paragraph 1', part: { find: '48.2' }, text: '999' })).toContain('linksMayGo')
    expect(refusal(file, { edit: 'splitParagraph', at: 'paragraph 1', offset: 11 })).toContain('linked number')
    does(file, { edit: 'setText', at: 'paragraph 1', part: { find: '48.2' }, text: '999', linksMayGo: true })
    expect(file.reader.margin.links).toEqual([])
    expect(words(file)[0]).toBe('Net debt 999USD')
  })
  it('L01 L07 no longer calls a number linked when somebody typed over it in Word', () => {
    const file = opened(rewritten(linked('Net debt  USD'), 'word/document.xml', (text) => text.replace('>48.2<', '>999<')))
    expect(file.reader.margin.links).toEqual([])
    expect(words(file)[0]).toBe('Net debt 999 USD')
    expect(unsourced(file)).toContain('999')
    expect(writeXml(file.reader.tree(file.reader.main) ?? element('none', {}), false)).not.toContain('office:l_')
    expect(opened(rewritten(linked(), 'word/document.xml', (text) => text.replace('Net debt', 'Net sum'))).reader.margin.links.map((l) => l.state)).toEqual(['current'])
  })
  it('L01 gives a copied number a link of its own', () => {
    const file = opened(rewritten(linked(), 'word/document.xml', (text) => text.replace('Last</w:t></w:r>', (said) => `${said}${holding(text).replace(/<w:id w:val="[^"]*"\/>/, '<w:id w:val="77"/>')}`)))
    expect(words(file)).toEqual(['Net debt 48.2USD', 'Last48.2'])
    const { links } = file.reader.margin, tags = JSON.stringify(file.reader.blocks.map((b) => b.element)).match(/office:l_\w+/g) ?? []
    expect(links).toHaveLength(2)
    expect(new Set(tags)).toEqual(new Set(links.map((l) => `office:${l.id}`)))
    expect(tags).toHaveLength(2)
    expect(new Set(links.map((l) => file.reader.addressOf(l.at)?.slice(0, 11)))).toEqual(new Set(['paragraph 1', 'paragraph 2']))
    does(file, { edit: 'removeLink', at: 'paragraph 2' })
    expect(file.reader.margin.links).toHaveLength(1)
    expect(JSON.stringify(file.reader.blocks[1]?.element)).not.toContain('office:l_')
  })
  it('L06 says only of the number itself that it came from an old link', () => {
    const file = old(linked('Fund 100, Net  USD on 31.12', 14))
    expect(words(file)[0]).toBe('Fund 100, Net 48.2 USD on 31.12')
    does(file, { edit: 'removeLink', at: 'paragraph 1', oldIsFine: true })
    expect(file.reader.margin.sources.map((s) => file.reader.addressOf(s.at))).toEqual(['paragraph 1 "48.2"'])
    expect(unsourced(file)).toContain('100, 31.12')
  })
})
