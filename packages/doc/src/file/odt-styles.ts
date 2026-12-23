import { at, child, childrenOf, element, elementsOf, withChildren, type Element } from '@office/ooxml'
import type { StyleSheet } from '../model/style-sheet.ts'
import { put, setting, valueOf } from '../model/tree.ts'
import { paragraphProperties, runProperties, sizeOf, type OdtLook, type OdtTabs } from './odt-looks.ts'
import { badOdt } from './odt-package.ts'

type Family = 'paragraph' | 'text' | 'table' | 'table-column' | 'table-row' | 'table-cell'
const wanted: ReadonlySet<string> = new Set(['paragraph', 'text', 'table', 'table-column', 'table-row', 'table-cell'])
const usualSize = 12
const deepest = 40
const key = (family: string, name: string): string => family + ' ' + name
function indexed(root: Element | undefined): ReadonlyMap<string, Element> {
  const found = new Map<string, Element>()
  for (const e of childrenOf(root, 'style:style')) {
    const family = e.attributes['style:family'] ?? ''
    if (wanted.has(family)) found.set(key(family, e.attributes['style:name'] ?? ''), e)
  }
  return found
}
const decoded = (name: string): string =>
  name.replaceAll(/_([0-9a-f]{2,4})_/gi, (_, hex: string) => String.fromCharCode(Number.parseInt(hex, 16)))
export const shownName = (style: Element): string => {
  const said = style.attributes['style:display-name'] ?? decoded(style.attributes['style:name'] ?? '')
  return said
    .replaceAll(/[\p{Cc}]/gu, ' ')
    .trim()
    .slice(0, 200)
}
const lookIn = (e: Element | undefined, name: string): OdtLook => child(e, `style:${name}-properties`)?.attributes ?? {}
const stopsIn = (e: Element | undefined): readonly Element[] | undefined => {
  const stops = at(e, 'style:paragraph-properties', 'style:tab-stops')
  return stops === undefined ? undefined : childrenOf(stops, 'style:tab-stop')
}
const familyOf = (kind: 'paragraph' | 'character'): Family => (kind === 'character' ? 'text' : 'paragraph')

export interface OdtParagraphLook {
  readonly style: string | undefined
  readonly paragraph: OdtLook
  readonly text: OdtLook
  readonly size: number
  readonly under: OdtLook
  readonly tabs: OdtTabs | undefined
  readonly breakAfter: boolean
  readonly master: string | undefined
}
export interface OdtTextLook {
  readonly named: { readonly id: string; readonly look: OdtLook } | undefined
  readonly look: OdtLook
  readonly size: number
  readonly under: OdtLook
}
export class OdtStyles {
  readonly faces: ReadonlyMap<string, string>
  readonly #common: ReadonlyMap<string, Element>
  readonly #defaults: ReadonlyMap<string, Element>
  readonly #ids = new Map<string, string>()
  readonly #sizes = new Map<string, number>()
  readonly #looks = new Map<string, OdtLook>()
  readonly made: readonly Element[]
  readonly outlines: ReadonlyMap<string, string>
  constructor(roots: readonly (Element | undefined)[], sheet: StyleSheet) {
    const common = roots.map((root) => child(root, 'office:styles'))
    this.faces = new Map(
      roots.flatMap((root) =>
        childrenOf(child(root, 'office:font-face-decls'), 'style:font-face').flatMap((e) => {
          const name = e.attributes['style:name'],
            family = e.attributes['svg:font-family']
          return name === undefined || family === undefined ? [] : [[name, family] as const]
        }),
      ),
    )
    this.#common = new Map(common.flatMap((root) => [...indexed(root)]))
    this.#defaults = new Map(
      common.flatMap((root) =>
        childrenOf(root, 'style:default-style').map((e) => [e.attributes['style:family'] ?? '', e] as const),
      ),
    )
    if (this.#common.size > 4000) badOdt('Too many styles')
    this.made = this.#translated(sheet)
    this.outlines = new Map(
      this.made.flatMap((e) => {
        const level = valueOf(child(e, 'w:pPr'), 'w:outlineLvl')
        return level === undefined ? [] : [[e.attributes['w:styleId'] ?? '', level] as const]
      }),
    )
  }
  get defaults(): Element {
    const base = this.#defaults.get('paragraph'),
      text = lookIn(base, 'text')
    return element('w:docDefaults', {}, [
      element('w:rPrDefault', {}, [
        runProperties({ 'fo:font-family': 'Liberation Serif', ...text }, sizeOf(text, usualSize), this.faces),
      ]),
      element('w:pPrDefault', {}, [paragraphProperties(lookIn(base, 'paragraph'), {})]),
    ])
  }
  #translated(sheet: StyleSheet): readonly Element[] {
    const styles = [...this.#common.values()].flatMap((e) => {
      const family = e.attributes['style:family']
      return family === 'paragraph' || family === 'text'
        ? [{ e, kind: family === 'text' ? ('character' as const) : ('paragraph' as const) }]
        : []
    })
    const taken = new Set(sheet.all.map((s) => s.id))
    for (const { e, kind } of styles) {
      const own = e.attributes['style:name'] ?? ''
      const there = sheet.named(own === 'Standard' ? 'Normal' : shownName(e), kind)?.id
      let id = there ?? `Odt${styles.findIndex((s) => s.e === e) + 1}`
      while (there === undefined && taken.has(id)) id += 'a'
      if ([...this.#ids.values()].includes(id)) id = `Odt${this.#ids.size}same`
      taken.add(id)
      this.#ids.set(key(familyOf(kind), own), id)
    }
    return styles.map(({ e, kind }) => this.#style(e, kind, sheet))
  }
  #style(e: Element, kind: 'paragraph' | 'character', sheet: StyleSheet): Element {
    const family = familyOf(kind),
      own = e.attributes['style:name'] ?? '',
      id = this.id(family, own) ?? own,
      standard = sheet.style(id),
      parent = this.id(family, e.attributes['style:parent-style-name']),
      next = this.id(family, e.attributes['style:next-style-name']),
      text = lookIn(e, 'text'),
      said = e.attributes['style:default-outline-level'],
      outline = Number(said ?? '')
    const level = said === '' ? 9 : outline >= 1 && outline <= 9 ? outline - 1 : undefined
    const filled = (made: Element): readonly Element[] => (made.children.length === 0 ? [] : [made])
    return element(
      'w:style',
      {
        'w:type': kind,
        'w:default': standard?.standard === true ? '1' : undefined,
        'w:customStyle': standard === undefined ? '1' : undefined,
        'w:styleId': id,
      },
      [
        setting('w:name', standard?.name ?? shownName(e)),
        parent === undefined || parent === id ? undefined : setting('w:basedOn', parent),
        next === undefined ? undefined : setting('w:next', next),
        element('w:qFormat'),
        ...(kind === 'character'
          ? []
          : filled(
              paragraphProperties(lookIn(e, 'paragraph'), {
                outline: level,
                tabs: this.tabs(e),
              }),
            )),
        ...filled(
          runProperties(text, text['fo:font-size'] === undefined ? undefined : this.size(family, own), this.faces),
        ),
      ],
    )
  }
  tabs(e: Element | undefined): OdtTabs | undefined {
    const own = stopsIn(e)
    if (own === undefined) return undefined
    let above = this.common('paragraph', e?.attributes['style:parent-style-name'])
    for (let depth = 0; above !== undefined && stopsIn(above) === undefined && depth < deepest; depth++)
      above = this.common('paragraph', above.attributes['style:parent-style-name'])
    return { own, inherited: stopsIn(above) ?? [] }
  }
  id(family: Family, name: string | undefined): string | undefined {
    return name === undefined ? undefined : this.#ids.get(key(family, name))
  }
  common(family: Family, name: string | undefined): Element | undefined {
    return name === undefined ? undefined : this.#common.get(key(family, name))
  }
  look(family: Family, name: string | undefined, depth = 0): OdtLook {
    const style = this.common(family, name)
    if (style === undefined || depth > deepest) return {}
    const at = key(family, name ?? ''),
      known = this.#looks.get(at)
    if (known !== undefined) return known
    const made = {
      ...this.look(family, style.attributes['style:parent-style-name'], depth + 1),
      ...lookIn(style, 'text'),
    }
    this.#looks.set(at, made)
    return made
  }
  size(family: Family, name: string | undefined, depth = 0): number {
    const style = this.common(family, name)
    if (style === undefined || depth > deepest)
      return sizeOf(lookIn(this.#defaults.get('paragraph'), 'text'), usualSize)
    const at = key(family, name ?? ''),
      known = this.#sizes.get(at)
    if (known !== undefined) return known
    const made = sizeOf(
      lookIn(style, 'text'),
      this.size(family, style.attributes['style:parent-style-name'], depth + 1),
    )
    this.#sizes.set(at, made)
    return made
  }
  scope(automatic: Element | undefined): OdtScope {
    return new OdtScope(this, indexed(automatic))
  }
}
export class OdtScope {
  readonly sheet: OdtStyles
  readonly #own: ReadonlyMap<string, Element>
  constructor(sheet: OdtStyles, own: ReadonlyMap<string, Element>) {
    this.sheet = sheet
    this.#own = own
  }
  properties(family: Family, name: string | undefined, kind: string): OdtLook {
    const own = name === undefined ? undefined : this.#own.get(key(family, name))
    const common = this.sheet.common(family, own === undefined ? name : own.attributes['style:parent-style-name'])
    return { ...lookIn(common, kind), ...lookIn(own, kind) }
  }
  paragraph(name: string | undefined): OdtParagraphLook {
    const own = name === undefined ? undefined : this.#own.get(key('paragraph', name)),
      parent = own === undefined ? name : own.attributes['style:parent-style-name'],
      common = this.sheet.common('paragraph', parent),
      paragraph = lookIn(own, 'paragraph'),
      text = lookIn(own, 'text')
    const master = own?.attributes['style:master-page-name'] ?? common?.attributes['style:master-page-name']
    return {
      style: this.sheet.id('paragraph', parent),
      paragraph,
      text,
      size: sizeOf(text, this.sheet.size('paragraph', parent)),
      under: this.sheet.look('paragraph', parent),
      tabs: this.sheet.tabs(own),
      breakAfter: (paragraph['fo:break-after'] ?? lookIn(common, 'paragraph')['fo:break-after']) === 'page',
      master: master === '' ? undefined : master,
    }
  }
  text(name: string | undefined, outer: OdtTextLook): OdtTextLook {
    if (name === undefined) return outer
    const own = this.#own.get(key('text', name)),
      parent = own === undefined ? name : own.attributes['style:parent-style-name'],
      common = this.sheet.common('text', parent),
      over = lookIn(own, 'text'),
      id = this.sheet.id('text', parent)
    if (id === undefined) return { ...outer, look: { ...outer.look, ...over }, size: sizeOf(over, outer.size) }
    const look = this.sheet.look('text', parent),
      left = Object.entries({ ...outer.named?.look, ...outer.look }).filter(([name]) => look[name] === undefined)
    return {
      named: { id, look },
      look: { ...Object.fromEntries(left), ...over },
      size: sizeOf(over, sizeOf(lookIn(common, 'text'), outer.size)),
      under: outer.under,
    }
  }
}
export function sheetWith(template: Element, styles: OdtStyles): Element {
  const replaced = new Set(styles.made.map((e) => e.attributes['w:styleId']))
  const plainNormal = replaced.has('Normal')
    ? []
    : [
        element('w:style', { 'w:type': 'paragraph', 'w:default': '1', 'w:styleId': 'Normal' }, [
          setting('w:name', 'Normal'),
          element('w:qFormat'),
        ]),
      ]
  const kept = elementsOf(template).filter(
    (e) => e.name === 'w:style' && !replaced.has(e.attributes['w:styleId']) && e.attributes['w:styleId'] !== 'Normal',
  )
  return put(withChildren(template, [...plainNormal, ...styles.made, ...kept]), styles.defaults)
}
