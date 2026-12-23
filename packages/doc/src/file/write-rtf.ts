import { bytesOfText } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { noLayers } from '../model/formatting.ts'
import { finishedParagraph } from '../model/paragraph-format.ts'
import { finishedRun } from '../model/run-format.ts'
import { RtfBlocks } from './rtf-blocks.ts'
import { rtfParagraph, rtfRun } from './rtf-looks.ts'
import { rtfName, rtfText, RtfTables, twip } from './rtf-text.ts'
import type { StoryBlock, StoryEdge, StoryPage, WrittenStory } from './story-parts.ts'

class RtfStyles {
  readonly #doc: DocReader
  readonly #tables: RtfTables
  readonly #ids = new Map<string, number>()
  readonly #written: string[] = []
  constructor(doc: DocReader, tables: RtfTables) {
    this.#doc = doc
    this.#tables = tables
  }
  get sheet(): string {
    return `{\\stylesheet${this.#written.join('')}}`
  }
  readonly use = (id: string | undefined): number => {
    const { formatting } = this.#doc,
      style = formatting.sheet.style(id) ?? formatting.sheet.standard('paragraph'),
      known = this.#ids.get(style?.id ?? '')
    if (known !== undefined) return known
    const parentId = formatting.sheet.chain(style?.id).at(-2)?.id,
      parent = parentId === undefined ? undefined : this.use(parentId),
      number = this.#ids.size
    this.#ids.set(style?.id ?? '', number)
    const format = finishedParagraph(formatting.direct(undefined, style?.id, noLayers)),
      look = finishedRun(formatting.runLayers(undefined, style?.id))
    this.#written.push(
      [
        `{\\s${number}${rtfParagraph(format, format.pageBreakBefore, this.#tables)}${rtfRun(look, this.#tables)}`,
        `${parent === undefined ? '' : `\\sbasedon${parent}`}\\snext${number} ${rtfName(style?.name ?? 'Normal')};}`,
      ].join(''),
    )
    return number
  }
}
const pageSetup = (page: StoryPage): string =>
  [
    `\\paperw${twip(page.width)}\\paperh${twip(page.height)}`,
    `\\margl${twip(page.left)}\\margr${twip(page.right)}\\margt${twip(page.top)}\\margb${twip(page.bottom)}`,
    `\\headery${twip(page.header)}\\footery${twip(page.footer)}`,
    page.width > page.height ? '\\landscape' : '',
  ].join('')
export function writeRtf(
  doc: DocReader,
  { page, blocks, header, footer }: WrittenStory,
  note: (text: string) => void,
  limit: number,
): Uint8Array | undefined {
  const tables = new RtfTables(),
    styles = new RtfStyles(doc, tables)
  let left = limit
  const room = (length: number): boolean => {
    left -= length
    return left >= 0
  }
  styles.use(undefined)
  const writer = new RtfBlocks({ formatting: doc.formatting, tables, styleOf: styles.use, note, room }),
    region = (word: string, content: readonly StoryBlock[]): string =>
      content.length === 0 ? '' : `{\\${word} ${writer.write(content)}}\n`,
    regions = (word: string, { usual, first = [], even }: StoryEdge): string =>
      [
        even === undefined ? region(word, usual) : region(`${word}l`, even) + region(`${word}r`, usual),
        region(`${word}f`, first),
      ].join('')
  const switches = `${header.even === undefined ? '' : '\\facingp'}\\ftnbj\\aenddoc${header.first === undefined ? '' : '\\titlepg'}`
  const body = [regions('header', header), regions('footer', footer), writer.write(blocks)].join('')
  const whole = [
    '{\\rtf1\\ansi\\ansicpg1252\\uc1\\deff0',
    tables.fonts,
    tables.colours,
    styles.sheet,
    writer.lists.tables,
    `{\\info{\\title ${rtfText(doc.title)}}}`,
    `${pageSetup(page)}${switches}`,
    `${body}}`,
  ].join('\n')
  return left < 0 || whole.length > limit ? undefined : bytesOfText(whole)
}
