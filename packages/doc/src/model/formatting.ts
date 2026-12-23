import { child, type Element } from '@office/ooxml'
import { Numbering } from './numbering.ts'
import {
  finishedParagraph,
  layeredParagraph,
  readParagraph,
  type ListPlace,
  type ParagraphFormat,
  type PartialParagraph,
} from './paragraph-format.ts'
import { finishedRun, readRun, withStyleToggles, type PartialRun, type RunFormat } from './run-format.ts'
import { StyleSheet, type StyleLayers, type TableLayer } from './style-sheet.ts'
import { readTheme } from './theme.ts'
import { valueOf } from './tree.ts'

export const noLayers: Readonly<StyleLayers> = { paragraph: {}, run: {} }

export class Formatting {
  readonly sheet: StyleSheet
  readonly numbering: Numbering
  readonly looks: readonly (Element | undefined)[]
  readonly #styles = new Map<string, PartialParagraph>()
  readonly #paragraphs = new WeakMap<Element, { readonly inside: StyleLayers; readonly format: ParagraphFormat }>()
  readonly #styled = new WeakMap<Element, { readonly style: string | undefined }>()
  readonly #runs = new WeakMap<Element, PartialRun>()
  readonly #inTables = new Map<string, StyleLayers>()
  constructor(styles: Element | undefined, numbers: Element | undefined, theme: Element | undefined) {
    this.looks = [styles, numbers, theme]
    this.sheet = new StyleSheet(styles, readTheme(theme))
    this.numbering = new Numbering(numbers, this.sheet)
  }
  styleOf(p: Element): string | undefined {
    const known = this.#styled.get(p)
    if (known !== undefined) return known.style
    const asked = valueOf(child(p, 'w:pPr'), 'w:pStyle')
    const style = this.sheet.style(asked)?.kind === 'paragraph' ? asked : this.sheet.standard('paragraph')?.id
    this.#styled.set(p, { style })
    return style
  }
  paragraph(p: Element, inside: StyleLayers = noLayers): ParagraphFormat {
    const known = this.#paragraphs.get(p)
    if (known?.inside === inside) return known.format
    const format = finishedParagraph(this.direct(child(p, 'w:pPr'), this.styleOf(p), inside))
    this.#paragraphs.set(p, { inside, format })
    return format
  }
  direct(properties: Element | undefined, style: string | undefined, inside: StyleLayers): PartialParagraph {
    const under = layeredParagraph(
        layeredParagraph(this.sheet.defaults.paragraph, inside.paragraph),
        this.styleLayer(style),
      ),
      own = readParagraph(this.sheet.theme, properties)
    return layeredParagraph(
      own.list === undefined
        ? 'list' in own
          ? { ...under, list: undefined, ...this.#withoutListIndent(under, style) }
          : under
        : layeredParagraph(under, this.#levelOf(own.list)),
      own,
    )
  }
  styleLayer(id: string | undefined): PartialParagraph {
    if (id === undefined) return {}
    const known = this.#styles.get(id)
    if (known !== undefined) return known
    let made: PartialParagraph = {}
    for (const s of this.sheet.chain(id)) {
      const own = readParagraph(this.sheet.theme, child(s.element, 'w:pPr')),
        list = this.#placeOf(own.list, s.element, id)
      made = layeredParagraph(
        list === undefined ? made : layeredParagraph(made, this.#levelOf(list)),
        list === undefined ? own : { ...own, list },
      )
    }
    this.#styles.set(id, made)
    return made
  }
  run(r: Element | undefined, p: Element, inside: StyleLayers = noLayers, language?: string): RunFormat {
    return finishedRun(this.runLayers(child(r, 'w:rPr'), this.styleOf(p), inside, language))
  }
  runLayers(
    properties: Element | undefined,
    style: string | undefined,
    inside: StyleLayers = noLayers,
    language?: string,
  ): PartialRun {
    const under = {
      ...this.sheet.defaults.run,
      ...(language === undefined ? {} : { language }),
      ...withStyleToggles(inside.run, this.sheet.layers(style).run),
    }
    if (properties === undefined) return under
    return {
      ...withStyleToggles(under, this.sheet.layers(valueOf(properties, 'w:rStyle')).run),
      ...this.#own(properties),
    }
  }
  mark(p: Element, inside: StyleLayers = noLayers): RunFormat {
    return finishedRun(this.markLayers(p, inside))
  }
  markLayers(p: Element, inside: StyleLayers = noLayers): PartialRun {
    return this.runLayers(child(child(p, 'w:pPr'), 'w:rPr'), this.styleOf(p), inside)
  }

  inTable(style: string | undefined, layers: readonly TableLayer[]): StyleLayers {
    const key = `${style ?? ''}|${layers.map((l) => l.part).join()}`,
      known = this.#inTables.get(key)
    if (known !== undefined) return known
    const made = layers.reduce<StyleLayers>(
      (under, l) => ({ paragraph: layeredParagraph(under.paragraph, l.paragraph), run: { ...under.run, ...l.run } }),
      { paragraph: {}, run: {} },
    )
    this.#inTables.set(key, made)
    return made
  }

  #own(properties: Element): PartialRun {
    const known = this.#runs.get(properties)
    if (known !== undefined) return known
    const made = readRun(this.sheet.theme, properties)
    this.#runs.set(properties, made)
    return made
  }
  #levelOf(list: ListPlace): PartialParagraph {
    return this.numbering.level(list.list, list.level)?.paragraph ?? {}
  }
  #placeOf(list: ListPlace | undefined, style: Element, asked: string): ListPlace | undefined {
    if (list === undefined) return undefined
    return valueOf(child(child(style, 'w:pPr'), 'w:numPr'), 'w:ilvl') !== undefined
      ? list
      : this.numbering.place({ list: list.list, level: -1 }, asked)
  }
  #withoutListIndent(under: PartialParagraph, style: string | undefined): PartialParagraph {
    const list = under.list
    if (
      list === undefined ||
      this.sheet.chain(style).some((s) => child(child(s.element, 'w:pPr'), 'w:ind') !== undefined)
    )
      return {}
    return { left: 0, first: 0 }
  }
}
