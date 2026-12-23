import { element, type Element } from '@office/ooxml'
import { noLayers, type Formatting } from '../model/formatting.ts'
import { finishedParagraph, type ParagraphFormat } from '../model/paragraph-format.ts'
import { finishedRun, type RunFormat } from '../model/run-format.ts'
import type { Style } from '../model/style-sheet.ts'
import type { OdtLook } from './odt-looks.ts'
import { changedLook, ownTextLook, paragraphLook, pt, textLook } from './odt-written-looks.ts'

const encoded = (name: string): string =>
  name.replaceAll(/[^A-Za-z0-9.-]/g, (sign) => `_${(sign.codePointAt(0) ?? 32).toString(16).padStart(2, '0')}_`)
const spoken = (name: string): string => name.replace(/^heading (?=\d$)/i, 'Heading ')
export interface NamedLook {
  readonly name: string
  readonly paragraph: ParagraphFormat
  readonly text: RunFormat
}
export interface NamedTextLook {
  readonly name: string
  readonly look: OdtLook
}
const leaders: ReadonlyMap<string, string> = new Map([
  ['dot', 'dotted'],
  ['middleDot', 'dotted'],
  ['underscore', 'solid'],
  ['hyphen', 'dash'],
])
const kinds = { left: 'left', center: 'center', right: 'right', decimal: 'char', bar: 'left' } as const
export const tabsOf = ({ tabs }: ParagraphFormat): Element =>
  element(
    'style:tab-stops',
    {},
    tabs.map(({ at, kind, leader }) =>
      element('style:tab-stop', {
        'style:position': pt(at),
        'style:type': kinds[kind],
        'style:char': kind === 'decimal' ? '.' : undefined,
        'style:leader-style': leader === undefined ? undefined : (leaders.get(leader) ?? 'dotted'),
        'style:leader-text':
          leader === undefined ? undefined : leader === 'underscore' ? '_' : leader === 'hyphen' ? '-' : '.',
      }),
    ),
  )
export function properties(paragraph: OdtLook, text: OdtLook, tabs: Element | undefined): readonly Element[] {
  return [
    ...(Object.keys(paragraph).length === 0 && tabs === undefined
      ? []
      : [element('style:paragraph-properties', paragraph, tabs === undefined ? [] : [tabs])]),
    ...(Object.keys(text).length === 0 ? [] : [element('style:text-properties', text)]),
  ]
}
function named(wanted: string, taken: ReadonlySet<string>): string {
  const base = /^[A-Za-z_]/.test(wanted) ? wanted : `S${wanted}`
  let name = base
  for (let n = 2; taken.has(name); n++) name = `${base}.${n}`
  return name
}
const neutral = { 'fo:margin-left': '0pt', 'fo:margin-right': '0pt', 'fo:text-indent': '0pt' } as const
export class OdtNamedStyles {
  readonly #formatting: Formatting
  readonly #looks = new Map<string | undefined, NamedLook>()
  readonly #names = new Set<string>()
  readonly #texts = new Map<string, NamedTextLook>()
  readonly #textNames = new Set<string>()
  readonly #written: Element[] = []
  constructor(formatting: Formatting) {
    this.#formatting = formatting
  }
  get elements(): readonly Element[] {
    return this.#written
  }
  use(id: string | undefined): NamedLook {
    const { sheet } = this.#formatting,
      style = sheet.style(id)
    const known = this.#looks.get(style?.id)
    if (known !== undefined) return known
    const chain = sheet.chain(style?.id),
      parentId = chain.at(-2)?.id,
      parent = parentId === undefined ? undefined : this.use(parentId)
    const made: NamedLook = {
      name: named(style === undefined || style.standard ? 'Standard' : encoded(spoken(style.name)), this.#names),
      paragraph: finishedParagraph(this.#formatting.direct(undefined, style?.id, noLayers)),
      text: finishedRun(this.#formatting.runLayers(undefined, style?.id)),
    }
    this.#names.add(made.name)
    this.#looks.set(style?.id, made)
    this.#written.push(this.#style(style, made, parent))
    return made
  }
  text(id: string): NamedTextLook {
    const known = this.#texts.get(id)
    if (known !== undefined) return known
    const { sheet } = this.#formatting,
      style = sheet.style(id),
      above = sheet.chain(id).at(-2),
      parent = above === undefined || above.standard ? undefined : this.text(above.id)
    const said = style?.name ?? id,
      made: NamedTextLook = { name: named(encoded(said), this.#textNames), look: ownTextLook(sheet.layers(id).run) }
    this.#textNames.add(made.name)
    this.#texts.set(id, made)
    this.#written.push(
      element(
        'style:style',
        {
          'style:name': made.name,
          'style:display-name': said,
          'style:family': 'text',
          'style:parent-style-name': parent?.name,
        },
        properties({}, changedLook(made.look, parent?.look ?? {}), undefined),
      ),
    )
    return made
  }
  #style(style: Style | undefined, { name, paragraph, text }: NamedLook, parent: NamedLook | undefined): Element {
    const own = paragraphLook(paragraph, paragraph.pageBreakBefore),
      under = parent === undefined ? neutral : paragraphLook(parent.paragraph, parent.paragraph.pageBreakBefore)
    const outline = paragraph.outline
    return element(
      'style:style',
      {
        'style:name': name,
        'style:display-name': style === undefined || style.standard ? undefined : spoken(style.name),
        'style:family': 'paragraph',
        'style:parent-style-name': parent?.name,
        'style:default-outline-level':
          outline !== undefined ? outline + 1 : parent?.paragraph.outline === undefined ? undefined : '',
      },
      properties(
        changedLook(own, under),
        changedLook(textLook(text), parent === undefined ? {} : textLook(parent.text)),
        paragraph.tabs.length === 0 && (parent?.paragraph.tabs.length ?? 0) === 0 ? undefined : tabsOf(paragraph),
      ),
    )
  }
}
type AutomaticFamily = 'paragraph' | 'text' | 'table' | 'table-column' | 'table-row' | 'table-cell'
const letters = {
  paragraph: 'P',
  text: 'T',
  table: 'Ta',
  'table-column': 'Co',
  'table-row': 'Ro',
  'table-cell': 'Ce',
} as const
export class OdtAutomaticStyles {
  readonly #prefix: string
  readonly #names = new Map<string, string>()
  readonly #elements: Element[] = []
  constructor(prefix: string) {
    this.#prefix = prefix
  }
  get elements(): readonly Element[] {
    return this.#elements
  }
  use(family: AutomaticFamily, parent: string | undefined, content: readonly Element[]): string | undefined {
    if (content.length === 0) return parent
    const key = JSON.stringify([family, parent, content]),
      known = this.#names.get(key)
    if (known !== undefined) return known
    const name = `${this.#prefix}${letters[family]}${this.#names.size + 1}`
    this.#names.set(key, name)
    this.#elements.push(
      element(
        'style:style',
        { 'style:name': name, 'style:family': family, 'style:parent-style-name': parent },
        content,
      ),
    )
    return name
  }
}
