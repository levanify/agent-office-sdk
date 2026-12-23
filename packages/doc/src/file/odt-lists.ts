import { at, child, childrenOf, element, elementsOf, type Element } from '@office/ooxml'
import { hashOf } from '../model/ids.ts'
import { listUse } from '../model/list-definitions.ts'
import { declared } from '../model/parts.ts'
import { setting, twips } from '../model/tree.ts'
import { length, runProperties } from './odt-looks.ts'
import type { OdtStyles } from './odt-styles.ts'
import { badOdt } from './odt-package.ts'

const step = 18,
  mostLists = 30_000
const formats: ReadonlyMap<string, string> = new Map([
  ['1', 'decimal'],
  ['a', 'lowerLetter'],
  ['A', 'upperLetter'],
  ['i', 'lowerRoman'],
  ['I', 'upperRoman'],
  ['', 'none'],
])
export function firstNumber(text: string | undefined): number | undefined {
  if (text === undefined) return undefined
  if (!/^\d{1,9}$/.test(text)) badOdt('Invalid list number')
  return Number(text)
}
const isPrivate = (sign: string): boolean => /[\uE000-\uF8FF]/.test(sign)
interface Defined {
  readonly id: string
  readonly levels: ReadonlyMap<number, Level>
}
interface Level {
  readonly made: Element
  readonly start: number
  readonly left: number
}
export interface ListUse {
  readonly number: string
  readonly style: string
}
export class OdtLists {
  readonly #styles: OdtStyles
  readonly #note: (text: string) => void
  readonly #common: ReadonlyMap<string, Element>
  readonly #defined = new Map<string, Defined>()
  readonly #abstracts: Element[] = []
  readonly #numbers: Element[] = []
  readonly #outline: Element | undefined
  readonly #numbersHeading: readonly boolean[]
  #outlineUse: ListUse | undefined
  constructor(root: Element | undefined, styles: OdtStyles, note: (text: string) => void) {
    const common = child(root, 'office:styles')
    this.#styles = styles
    this.#note = note
    this.#common = new Map(childrenOf(common, 'text:list-style').map((e) => [e.attributes['style:name'] ?? '', e]))
    this.#outline = child(common, 'text:outline-style')
    const levels = this.#outline === undefined ? [] : elementsOf(this.#outline)
    this.#numbersHeading = Array.from({ length: 9 }, (_, level) => {
      const own = levels.find((e) => e.attributes['text:level'] === String(level + 1))
      return (own?.attributes['style:num-format'] ?? '') !== ''
    })
  }
  use(name: string, own: ReadonlyMap<string, Element>, scope: string): ListUse {
    const automatic = own.get(name),
      style = automatic === undefined ? `common ${name}` : `${scope} ${name}`
    const { levels } = this.#define(style, automatic ?? this.#common.get(name))
    return this.#number(style, new Map([[0, levels.get(0)?.start ?? 1]]))
  }
  restarted(use: ListUse, level: number, from: number): ListUse {
    return this.#number(use.style, new Map([[level, from]]))
  }
  left(use: ListUse, level: number): number {
    return this.#defined.get(use.style)?.levels.get(level)?.left ?? step * (level + 1)
  }
  heading(level: number): string | undefined {
    if (!this.#numbersHeading[level]) return undefined
    if (this.#outlineUse === undefined) {
      this.#define('outline', this.#outline)
      this.#outlineUse = this.#number('outline', new Map())
    }
    return this.#outlineUse.number
  }
  get tree(): Element | undefined {
    return this.#numbers.length === 0
      ? undefined
      : element('w:numbering', declared('w'), [...this.#abstracts, ...this.#numbers])
  }
  #number(style: string, starts: ReadonlyMap<number, number>): ListUse {
    if (this.#numbers.length === mostLists) badOdt('Too many lists')
    const number = String(this.#numbers.length + 1)
    this.#numbers.push(listUse(number, this.#defined.get(style)?.id ?? '1', starts))
    return { number, style }
  }
  #define(style: string, source: Element | undefined): Defined {
    const known = this.#defined.get(style)
    if (known !== undefined) return known
    if (this.#defined.size > 4000) badOdt('Too many list styles')
    const levels = new Map<number, Level>()
    for (const e of source === undefined ? [] : elementsOf(source)) {
      const level = Number(e.attributes['text:level'] ?? '') - 1
      if (Number.isInteger(level) && level >= 0 && level < 9) levels.set(level, this.#level(e, level))
    }
    for (let level = 0; level < 9; level++) {
      const bullet = element('text:list-level-style-bullet', { 'text:bullet-char': '•' })
      if (!levels.has(level)) levels.set(level, this.#level(bullet, level))
    }
    const id = String(this.#defined.size + 1),
      made: Defined = { id, levels }
    this.#defined.set(style, made)
    const mark = hashOf(`odt list ${id}`).toString(16).toUpperCase().padStart(8, '0')
    const ordered = [...levels].sort((a, b) => a[0] - b[0]).map(([, level]) => level.made)
    this.#abstracts.push(
      element('w:abstractNum', { 'w:abstractNumId': id }, [
        setting('w:nsid', mark),
        setting('w:multiLevelType', 'multilevel'),
        setting('w:tmpl', mark),
        ...ordered,
      ]),
    )
    return made
  }
  #level(e: Element, level: number): Level {
    const properties = child(e, 'style:list-level-properties'),
      aligned = child(properties, 'style:list-level-label-alignment'),
      wide = length(properties?.attributes['text:min-label-width']) ?? 0,
      old = (length(properties?.attributes['text:space-before']) ?? 0) + wide
    const left = length(aligned?.attributes['fo:margin-left']) ?? (old > 0 ? old : step * (level + 1)),
      hanging = -(length(aligned?.attributes['fo:text-indent']) ?? -(old > 0 ? wide : step)),
      follow = aligned?.attributes['text:label-followed-by'],
      start = firstNumber(e.attributes['text:start-value']) ?? 1
    const { format, text, look } =
      e.name.endsWith('number') || e.name.startsWith('text:outline') ? this.#numbered(e, level) : this.#bullet(e)
    return {
      start,
      left,
      made: element('w:lvl', { 'w:ilvl': level }, [
        setting('w:start', start),
        setting('w:numFmt', format),
        follow === 'space' || follow === 'nothing' ? setting('w:suff', follow) : undefined,
        setting('w:lvlText', text),
        setting('w:lvlJc', 'left'),
        element('w:pPr', {}, [
          element('w:ind', {
            'w:left': twips(left),
            'w:hanging': hanging < 0 ? undefined : twips(hanging),
            'w:firstLine': hanging < 0 ? twips(-hanging) : undefined,
          }),
        ]),
        ...(look.children.length === 0 ? [] : [look]),
      ]),
    }
  }
  #numbered(e: Element, level: number) {
    const said = e.attributes['style:num-format'] ?? '',
      format = formats.get(said)
    if (format === undefined) this.#note('An unsupported list number format was changed to 1, 2, 3.')
    const levels = Math.min(level + 1, Math.max(1, firstNumber(e.attributes['text:display-levels']) ?? 1))
    const numbers = Array.from({ length: levels }, (_, i) => `%${level + 2 - levels + i}`).join('.')
    const plain = (text: string | undefined): string => (text ?? '').replaceAll('%', '').slice(0, 40)
    const shown = format === 'none' ? '' : numbers,
      text = plain(e.attributes['style:num-prefix']) + shown + plain(e.attributes['style:num-suffix'])
    return {
      format: format === 'none' && text !== '' ? 'decimal' : (format ?? 'decimal'),
      text,
      look: this.#look(e, false),
    }
  }
  #bullet(e: Element) {
    if (e.name.endsWith('image')) this.#note('Picture bullets were changed to round bullets.')
    const sign = /./su.exec(e.attributes['text:bullet-char'] ?? '•')?.[0] ?? '•',
      face = at(e, 'style:text-properties')?.attributes['style:font-name'] ?? '',
      known = /symbol|wingdings/i.test(face) && !/opensymbol|starsymbol/i.test(face)
    return isPrivate(sign) && !known
      ? { format: 'bullet', text: '•', look: element('w:rPr') }
      : { format: 'bullet', text: sign, look: this.#look(e, true) }
  }
  #look(e: Element, withFont: boolean): Element {
    const look = child(e, 'style:text-properties')?.attributes ?? {}
    const made = runProperties(look, undefined, this.#styles.faces)
    return withFont ? made : { ...made, children: elementsOf(made).filter((c) => c.name !== 'w:rFonts') }
  }
}
