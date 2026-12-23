import { bytesOfText, element, type Element } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { finishedRun } from '../model/run-format.ts'
import { HtmlBlocks, webLanguage } from './html-blocks.ts'
import { pt } from './html-looks.ts'
import { writtenHtml } from './html-text.ts'
import type { StoryBlock, StoryEdge, WrittenStory } from './story-parts.ts'

const policy = "default-src 'none'; img-src data:; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none'"
const usual = (): string =>
  [
    'body{margin:0;background:#ffffff;color:#000000}',
    'h1,h2,h3,h4,h5,h6,p{white-space:pre-wrap;tab-size:4;overflow-wrap:break-word}',
    'table{border-collapse:collapse;table-layout:fixed;max-width:100%}',
    'th{font-weight:inherit;text-align:inherit}',
    'img{max-width:100%}',
  ].join('\n')
const shownOnce = ({ usual, first }: StoryEdge, isTop: boolean): readonly StoryBlock[] =>
  isTop && first !== undefined && first.length > 0 ? first : usual
export function writeHtml(
  doc: DocReader,
  { page, blocks, header, footer }: WrittenStory,
  note: (text: string) => void,
  limit: number,
): Uint8Array | undefined {
  let left = limit
  const { formatting } = doc,
    ordinary = finishedRun(formatting.runLayers(undefined, formatting.sheet.standard('paragraph')?.id)),
    language = webLanguage(ordinary.language)
  const writer = new HtmlBlocks({
    formatting,
    note,
    language,
    room: (length) => {
      left -= length
      return left >= 0
    },
  })
  const top = shownOnce(header, true),
    end = shownOnce(footer, false),
    region = (name: 'header' | 'footer', content: readonly StoryBlock[]): readonly Element[] =>
      content.length === 0 ? [] : [element(name, {}, writer.write(content))]
  if (top.length + end.length > 0)
    note('The page header and footer appear once, at the top and bottom of the HTML page.')
  if ([header, footer].some(({ first, even }) => first !== undefined || even !== undefined))
    note('Other page headers and footers were left out of the HTML page.')
  const above = region('header', top),
    content = writer.write(blocks),
    { notes } = writer
  const width = Math.max(36, page.width - page.left - page.right)
  const body: readonly Element[] = [
    element('main', { style: `max-width:${pt(width)};margin:0 auto;padding:24pt` }, [
      ...above,
      ...content,
      ...(notes.length === 0
        ? []
        : [element('section', { role: 'doc-endnotes' }, [element('hr'), element('ol', {}, notes)])]),
      ...region('footer', end),
    ]),
  ]
  const html = element('html', { lang: language }, [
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
