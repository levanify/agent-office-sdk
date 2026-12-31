import { readAs, refuse } from '@office/core'
import { mayOpen } from '@office/draw'
import { Result, Schema } from 'effect'
import type { BlockInput, ParagraphInput, RunInput } from '../model/content-input.ts'
import { ParagraphStyleInput, TextStyleInput } from '../model/style-input.ts'

interface Around {
  readonly style: TextStyleInput
  readonly link: string | undefined
  readonly own: boolean
}
interface List {
  readonly ordered: boolean
  readonly level: number
}
type Words = Extract<RunInput, { readonly text: string }>
const breaks: ReadonlySet<string> = new Set([
  'P',
  'DIV',
  'H1',
  'H2',
  'H3',
  'H4',
  'H5',
  'H6',
  'LI',
  'BLOCKQUOTE',
  'PRE',
  'SECTION',
  'ARTICLE',
  'UL',
  'OL',
  'TABLE',
  'HEADER',
  'FOOTER',
  'DL',
  'DT',
  'DD',
  'FIGURE',
  'FIGCAPTION',
  'HR',
])
const skipped: ReadonlySet<string> = new Set(['STYLE', 'SCRIPT', 'TITLE', 'META', 'HEAD', 'NOSCRIPT', 'TEMPLATE'])
const asJson = (text: string): unknown => {
  try {
    return Schema.decodeUnknownSync(Schema.Unknown)(JSON.parse(text))
  } catch {
    return refuse('invalid', 'This is not JSON')
  }
}
const said = <Schema extends Schema.Codec<unknown, unknown>>(
  schema: Schema,
  text: string | null,
): Schema['Type'] | undefined => (text === null ? undefined : Result.getOrUndefined(readAs(schema, asJson(text))))
function styleIn(e: HTMLElement, { style, own }: Around): TextStyleInput {
  const exact = own ? said(TextStyleInput, e.getAttribute('data-ao-text')) : undefined
  if (exact !== undefined) return { ...style, ...exact }
  if (own) return style
  const { fontWeight, fontStyle, textDecorationLine, verticalAlign } = e.style,
    weight = fontWeight === 'bold' || Number(fontWeight) >= 600,
    name = e.tagName
  return {
    ...style,
    ...(fontWeight === ''
      ? /^(?:B|STRONG)$/.test(name)
        ? { bold: true }
        : {}
      : weight
        ? { bold: true }
        : 'bold' in style
          ? { bold: false }
          : {}),
    ...(fontStyle === 'italic' || (fontStyle === '' && /^(?:I|EM)$/.test(name)) ? { italic: true } : {}),
    ...(textDecorationLine.includes('underline') || name === 'U' ? { underline: true } : {}),
    ...(textDecorationLine.includes('line-through') || /^(?:S|DEL|STRIKE)$/.test(name) ? { strike: true } : {}),
    ...(verticalAlign === 'super' || name === 'SUP'
      ? { raised: 'super' as const }
      : verticalAlign === 'sub' || name === 'SUB'
        ? { raised: 'sub' as const }
        : {}),
  }
}
const aligned = (e: HTMLElement): ParagraphStyleInput =>
  e.style.textAlign === 'center'
    ? { align: 'centre' }
    : e.style.textAlign === 'right'
      ? { align: 'right' }
      : e.style.textAlign === 'justify'
        ? { align: 'justified' }
        : {}
const linkOf = (e: HTMLElement): string | undefined => {
  const to = e.tagName === 'A' ? e.getAttribute('href') : null
  return to !== null && mayOpen(to) ? to : undefined
}

class Reading {
  readonly #blocks: BlockInput[] = []
  #runs: Words[] = []
  #look: { readonly style?: ParagraphStyleInput; readonly named?: string } = {}
  #open = false
  text(words: string, { style, link }: Around): void {
    if (words === '') return
    const last = this.#runs.at(-1),
      key = JSON.stringify([style, link]),
      run: Words = {
        text: words,
        ...(Object.keys(style).length === 0 ? {} : { style }),
        ...(link === undefined ? {} : { link }),
      }
    if (last !== undefined && JSON.stringify([last.style ?? {}, last.link]) === key)
      this.#runs.splice(-1, 1, { ...last, text: last.text + words })
    else this.#runs.push(run)
  }
  get blocks(): readonly BlockInput[] {
    return this.#blocks
  }
  put(block: BlockInput): void {
    this.end(false)
    this.#blocks.push(block)
  }
  begin(look: { readonly style?: ParagraphStyleInput; readonly named?: string }): void {
    this.end(false)
    this.#look = look
    this.#open = true
  }
  end(keepEmpty: boolean, preserve = false): void {
    const runs = preserve ? this.#runs : trimmed(this.#runs),
      { style, named } = this.#look
    if (runs.length > 0 || (keepEmpty && this.#open)) {
      const made: ParagraphInput = {
        paragraph: runs.length === 0 ? '' : [...runs],
        ...(named === undefined ? {} : { named }),
        ...(style === undefined || Object.keys(style).length === 0 ? {} : { style }),
      }
      this.#blocks.push(made)
    }
    this.#runs = []
    this.#open = false
    this.#look = {}
  }
  get endsInSpace(): boolean {
    const text = this.#runs.at(-1)?.text
    return text === undefined || /[\s\v]$/.test(text)
  }
}
const trimmed = (runs: readonly Words[]): readonly Words[] =>
  runs
    .map((r, i) => ({
      ...r,
      text: (i === 0 ? r.text.replace(/^ +/, '') : r.text).replace(
        i === runs.length - 1 ? /(?<![ \v])[ \v]+$/ : /$^/,
        '',
      ),
    }))
    .filter((r) => r.text !== '')

function paragraphLook(
  e: HTMLElement,
  list: List | undefined,
  own: boolean,
): { readonly style?: ParagraphStyleInput; readonly named?: string } {
  const heading = /^H([1-6])$/.exec(e.tagName)?.[1],
    exact = own ? said(ParagraphStyleInput, e.getAttribute('data-ao-paragraph')) : undefined,
    named = own
      ? (e.getAttribute('data-ao-style') ?? undefined)
      : heading === undefined
        ? undefined
        : `Heading ${heading}`
  if (exact !== undefined) return { style: exact, ...(named === undefined ? {} : { named }) }
  const office = /level(\d)/.exec(e.getAttribute('style')?.match(/mso-list:[^;]*/)?.[0] ?? '')?.[1],
    marker =
      office === undefined
        ? undefined
        : e.querySelector('[style*="mso-list:Ignore"], [style*="mso-list: Ignore"]')?.textContent.trim()
  const bullet =
    office !== undefined
      ? {
          bullet:
            /[\p{L}\p{N}]/u.test(marker ?? '') && (marker ?? '').length > 1
              ? { numbers: '1.' as const }
              : ('bullet' as const),
          level: Number(office),
        }
      : list === undefined
        ? {}
        : { bullet: list.ordered ? { numbers: '1.' as const } : ('bullet' as const), level: Math.min(9, list.level) }
  return { style: { ...aligned(e), ...bullet }, ...(named === undefined ? {} : { named }) }
}
function read(into: Reading, node: Node, around: Around, list: List | undefined): void {
  if (node.nodeType === node.TEXT_NODE) {
    const kept =
        (node.parentElement?.closest('pre, [style*="white-space:pre"], [style*="white-space: pre"]') ?? undefined) !==
        undefined,
      words = (node.textContent ?? '').replace(/\r/g, ''),
      shown = kept ? words.replace(/\n/g, '\v') : words.replace(/[ \t\n]+/g, ' ')
    into.text(!kept && into.endsInSpace ? shown.replace(/^ /, '') : shown, around)
    return
  }
  if (
    !(node instanceof HTMLElement) ||
    skipped.has(node.tagName) ||
    node.style.display === 'none' ||
    /mso-list:\s*Ignore/i.test(node.getAttribute('style') ?? '')
  )
    return
  if (node.tagName === 'BR') {
    into.text('\v', around)
    return
  }
  if (node instanceof HTMLTableElement) {
    const rows = tableRows(node, around.own)
    if (rows.length > 0)
      into.put({
        table: {
          content: rows,
          headingRows: node.tHead === null ? 0 : Math.min(20, node.tHead.rows.length),
          totalRow: false,
        },
      })
    return
  }
  const link = linkOf(node) ?? around.link,
    next: Around = { style: styleIn(node, around), link, own: around.own },
    inner =
      node.tagName === 'UL' || node.tagName === 'OL'
        ? { ordered: node.tagName === 'OL', level: (list?.level ?? 0) + 1 }
        : list,
    block = breaks.has(node.tagName)
  if (block)
    into.begin(
      paragraphLook(
        node,
        node.tagName === 'LI' || node.closest('li') === null ? (node.tagName === 'LI' ? list : undefined) : list,
        around.own,
      ),
    )
  for (const c of node.childNodes) read(into, c, next, inner)
  if (block)
    into.end(node.tagName === 'P' && node.closest('li') === null, around.own && node.style.whiteSpace === 'pre-wrap')
}
function tableRows(
  table: HTMLTableElement,
  own: boolean,
): Extract<BlockInput, { readonly table: unknown }>['table']['content'] {
  const rows = [...table.rows]
      .slice(0, 2_000)
      .map((row) =>
        [...row.cells].slice(0, 63).map((cell) => {
          const inside = blocksInside(cell, own),
            bold = cell.tagName === 'TH' ? { style: { bold: true } } : {},
            runs = inside.flatMap((b, i): readonly RunInput[] =>
              !('paragraph' in b)
                ? []
                : [
                    ...(i > 0 ? [{ text: '\n' }] : []),
                    ...(typeof b.paragraph === 'string'
                      ? b.paragraph === ''
                        ? []
                        : [{ text: b.paragraph }]
                      : b.paragraph),
                  ],
            )
          return { ...(runs.length === 0 ? {} : { text: runs }), ...bold }
        }),
      )
      .filter((r) => r.length > 0),
    wide = Math.max(0, ...rows.map((r) => r.length))
  return rows.map((r) => [...r, ...Array.from({ length: wide - r.length }, () => ({}))])
}
function blocksInside(root: HTMLElement, own: boolean): readonly BlockInput[] {
  const into = new Reading()
  for (const c of root.childNodes) read(into, c, { style: {}, link: undefined, own }, undefined)
  into.end(false)
  return into.blocks
}
export function blocksInHtml(html: string): readonly BlockInput[] {
  const page = new DOMParser().parseFromString(html.replace(/<!--(?:Start|End)Fragment-->/g, ''), 'text/html')
  return blocksInside(page.body, page.querySelector('[data-ao="document"]') !== null)
}
