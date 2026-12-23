import { element, type Element } from '@office/ooxml'
import type { Formatting } from '../model/formatting.ts'
import type { ListLabel, ListLevel } from '../model/numbering.ts'
import { finishedRun } from '../model/run-format.ts'
import { changedLook, pt, textLook } from './odt-written-looks.ts'

const formats: ReadonlyMap<string, string> = new Map([
  ['decimal', '1'],
  ['lowerLetter', 'a'],
  ['upperLetter', 'A'],
  ['lowerRoman', 'i'],
  ['upperRoman', 'I'],
  ['none', ''],
])
const signs: ReadonlyMap<string, string> = new Map([
  ['\uF0B7', '•'],
  ['\uF0A7', '▪'],
  ['\uF0D8', '➢'],
  ['\uF0FC', '✔'],
])
interface Numbered {
  readonly prefix: string
  readonly suffix: string
  readonly levels: number
  readonly exact: boolean
}
export function numberedAs(text: string, depth: number): Numbered {
  const found = [...text.matchAll(/%([1-9])/g)],
    first = found[0],
    last = found.at(-1)
  if (first === undefined || last === undefined) return { prefix: text, suffix: '', levels: 1, exact: false }
  const middle = text.slice(first.index, last.index + 2),
    usual = Array.from({ length: found.length }, (_, i) => `%${depth + 2 - found.length + i}`).join('.')
  const exact = middle === usual
  return {
    prefix: text.slice(0, first.index),
    suffix: text.slice(last.index + 2),
    levels: exact ? found.length : 1,
    exact,
  }
}
export interface OdtListItem {
  readonly label: ListLabel
  readonly content: Element
}
interface Placed extends OdtListItem {
  readonly start: number | undefined
}
export class OdtListWriter {
  readonly #formatting: Formatting
  readonly #note: (text: string) => void
  readonly #prefix: string
  readonly #latest = new Map<string, string>()
  readonly #counts = new Map<string, (number | undefined)[]>()
  #written = 0
  readonly #styles: Element[] = []
  constructor(formatting: Formatting, prefix: string, note: (text: string) => void) {
    this.#formatting = formatting
    this.#prefix = prefix
    this.#note = note
  }
  get styles(): readonly Element[] {
    return this.#styles
  }
  list(items: readonly OdtListItem[]): Element {
    const list = items[0]?.label.list ?? '',
      before = this.#latest.get(list),
      id = `${this.#prefix}list${++this.#written}`
    if (before === undefined) this.#styles.push(this.#style(list))
    this.#latest.set(list, id)
    return element(
      'text:list',
      { 'xml:id': id, 'text:style-name': this.#nameOf(list), 'text:continue-list': before },
      this.#items(
        items.map((item) => ({ ...item, start: this.#startOf(item.label) })),
        0,
      ),
    )
  }
  readonly #nameOf = (list: string): string => `${this.#prefix}L${list.replaceAll(/[^\w]/g, '_')}`
  #startOf({ list, depth, level, number }: ListLabel): number | undefined {
    const counts = this.#counts.get(list) ?? []
    this.#counts.set(list, counts)
    const expected = (counts[depth] ?? level.start - 1) + 1
    counts.length = Math.max(counts.length, depth + 1)
    counts.splice(depth, counts.length, number)
    return level.format === 'bullet' || level.format === 'none' || expected === number ? undefined : number
  }
  #items(items: readonly Placed[], depth: number): readonly Element[] {
    const own = items.flatMap(({ label }, i) => (label.depth <= depth ? [i] : [])),
      starts = own[0] === 0 ? own : [-1, ...own]
    return starts.map((start, i) => {
      const item = start < 0 ? undefined : items[start],
        deeper = items.slice(start + 1, starts[i + 1])
      return element(item === undefined ? 'text:list-header' : 'text:list-item', { 'text:start-value': item?.start }, [
        ...(item === undefined ? [] : [item.content]),
        ...(deeper.length === 0 ? [] : [element('text:list', {}, this.#items(deeper, depth + 1))]),
      ])
    })
  }
  #style(list: string): Element {
    const levels = this.#formatting.numbering.list(list)?.levels ?? []
    return element(
      'text:list-style',
      { 'style:name': this.#nameOf(list) },
      levels.flatMap((level, depth) => (level === undefined || depth > 8 ? [] : [this.#level(level, depth)])),
    )
  }
  #level(level: ListLevel, depth: number): Element {
    const plain = textLook(finishedRun({})),
      look = changedLook(textLook(finishedRun(level.run)), plain),
      left = level.paragraph.left ?? 0
    const inside = [
      element('style:list-level-properties', { 'text:list-level-position-and-space-mode': 'label-alignment' }, [
        element('style:list-level-label-alignment', {
          'text:label-followed-by': level.after === 'tab' ? 'listtab' : level.after,
          'fo:margin-left': pt(left),
          'fo:text-indent': pt(level.paragraph.first ?? 0),
        }),
      ]),
      ...(Object.keys(look).length === 0 ? [] : [element('style:text-properties', look)]),
    ]
    if (level.format === 'bullet') {
      const sign = /./su.exec(level.text)?.[0] ?? '•',
        shown = signs.get(sign) ?? (/[\uE000-\uF8FF]/.test(sign) ? '•' : sign)
      const kept = shown === sign ? inside : inside.slice(0, 1)
      return element('text:list-level-style-bullet', { 'text:level': depth + 1, 'text:bullet-char': shown }, kept)
    }
    const { prefix, suffix, levels, exact } = numberedAs(level.text, depth),
      format = formats.get(level.format)
    if (format === undefined || (level.legal && levels > 1) || (!exact && level.format !== 'none' && level.text !== ''))
      this.#note('Some list numbers use the nearest number format.')
    const isSilent = level.format === 'none' || !level.text.includes('%')
    return element(
      'text:list-level-style-number',
      {
        'text:level': depth + 1,
        'style:num-format': isSilent ? '' : (format ?? '1'),
        'style:num-prefix': prefix === '' ? undefined : prefix,
        'style:num-suffix': suffix === '' ? undefined : suffix,
        'text:display-levels': levels > 1 ? levels : undefined,
        'text:start-value': level.start === 1 ? undefined : level.start,
      },
      inside,
    )
  }
}
