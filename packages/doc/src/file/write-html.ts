import { bytesOfText, element, type Element } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { HtmlBlocks } from './html-blocks.ts'
import { pt } from './html-looks.ts'
import { writtenHtml } from './html-text.ts'
import type { WrittenStory } from './story-parts.ts'

const policy = "default-src 'none'; img-src data:; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none'"
const usual = (): string =>
  [
    'body{margin:0;background:#ffffff;color:#000000}',
    'h1,h2,h3,h4,h5,h6,p{white-space:pre-wrap;tab-size:4;overflow-wrap:break-word}',
    'table{border-collapse:collapse;table-layout:fixed;max-width:100%}',
    'th{font-weight:inherit;text-align:inherit}',
    'img{max-width:100%}',
  ].join('\n')
export function writeHtml(
  doc: DocReader,
  { page, blocks, header, footer }: WrittenStory,
  note: (text: string) => void,
  limit: number,
): Uint8Array | undefined {
  let left = limit
  const writer = new HtmlBlocks({
    formatting: doc.formatting,
    room: (length) => {
      left -= length
      return left >= 0
    },
  })
  if (header.length > 0 || footer.length > 0) note('Page headers and footers were left out of the HTML page.')
  const content = writer.write(blocks),
    { notes } = writer
  const width = Math.max(36, page.width - page.left - page.right)
  const body: readonly Element[] = [
    element('main', { style: `max-width:${pt(width)};margin:0 auto;padding:24pt` }, [
      ...content,
      ...(notes.length === 0
        ? []
        : [element('section', { role: 'doc-endnotes' }, [element('hr'), element('ol', {}, notes)])]),
    ]),
  ]
  const html = element('html', {}, [
    element('head', {}, [
      element('meta', { charset: 'utf-8' }),
      element('meta', { 'http-equiv': 'Content-Security-Policy', content: policy }),
      element('meta', { name: 'viewport', content: 'width=device-width, initial-scale=1' }),
      element('title', {}, [doc.title === '' ? 'Document' : doc.title]),
      element('style', {}, [`${usual()}\n${writer.rules}`]),
    ]),
    element('body', {}, body),
  ])
  if (left < 0) return undefined
  const bytes = bytesOfText(`<!DOCTYPE html>\n${writtenHtml(html)}`)
  return bytes.length > limit ? undefined : bytes
}
