import { mayOpen } from '@office/draw'
import { child, element, elementsOf, type Element } from '@office/ooxml'
import { relationTypes } from '../model/parts.ts'
import { runProperties, type OdtLook } from './odt-looks.ts'
import { badOdt } from './odt-package.ts'
import type { OdtPictures, Relations } from './odt-pictures.ts'
import type { OdtScope, OdtTextLook } from './odt-styles.ts'

export interface InlineHost {
  readonly scope: OdtScope
  readonly to: Relations
  readonly pictures: OdtPictures
  readonly note: (text: string) => void
  readonly spend: (characters: number) => void
  readonly footnote: ((note: Element) => Element) | undefined
  readonly bookmark: (name: string) => string
}
const silent: ReadonlySet<string> = new Set([
  'text:soft-page-break',
  'text:change',
  'text:change-start',
  'text:change-end',
  'text:toc-mark',
  'text:toc-mark-start',
  'text:toc-mark-end',
  'text:alphabetical-index-mark',
  'text:reference-mark',
  'text:reference-mark-start',
  'text:reference-mark-end',
  'office:annotation-end',
  'text:ruby-text',
])
const switches = [
  'fo:font-weight',
  'fo:font-style',
  'fo:text-transform',
  'fo:font-variant',
  'style:text-line-through-style',
  'style:text-line-through-type',
] as const
const isOn = (said: string | undefined): boolean => said !== undefined && said !== 'normal' && said !== 'none'
const steady = ({ named, look, under }: OdtTextLook): OdtLook =>
  Object.fromEntries(
    switches.flatMap((name) => {
      const said = named?.look[name]
      return said === undefined || look[name] !== undefined || !isOn(under[name]) ? [] : [[name, said]]
    }),
  )
const objects = 'Embedded objects, equations and drawings were left out.'
export class OdtInline {
  readonly #children: Element[] = []
  readonly #boxes: Element[] = []
  readonly #host: InlineHost
  #into: Element[] = this.#children
  #words = ''
  #look: OdtTextLook | undefined
  #space: OdtTextLook | undefined
  #begun = false
  constructor(host: InlineHost) {
    this.#host = host
  }
  get children(): readonly Element[] {
    return this.#children
  }
  get boxes(): readonly Element[] {
    return this.#boxes
  }
  read(p: Element, look: OdtTextLook): this {
    this.#inside(p, look)
    this.#flush()
    return this
  }
  #run(look: OdtTextLook, nodes: readonly Element[]): Element {
    const { faces } = this.#host.scope.sheet
    const size = look.look['fo:font-size'] === undefined ? undefined : look.size
    const properties = runProperties({ ...steady(look), ...look.look }, size, faces, look.named?.id)
    return element('w:r', {}, properties.children.length === 0 ? nodes : [properties, ...nodes])
  }
  #flush(): void {
    if (this.#words !== '' && this.#look !== undefined)
      this.#into.push(this.#run(this.#look, [element('w:t', { 'xml:space': 'preserve' }, [this.#words])]))
    this.#words = ''
  }
  #add(text: string, look: OdtTextLook): void {
    if (this.#look !== look) this.#flush()
    this.#host.spend(text.length)
    this.#look = look
    this.#words += text
  }
  #settle(): void {
    const space = this.#space
    this.#space = undefined
    this.#begun = true
    if (space !== undefined) this.#add(' ', space)
  }
  #text(text: string, look: OdtTextLook): void {
    for (const word of text.match(/[ \t\r\n]+|[^ \t\r\n]+/g) ?? []) {
      if (/^[ \t\r\n]/.test(word)) this.#space = this.#begun ? (this.#space ?? look) : undefined
      else {
        this.#settle()
        this.#add(word.replaceAll(/[\p{Cc}]/gu, ''), look)
      }
    }
  }
  #node(node: Element, look: OdtTextLook): void {
    this.#settle()
    this.#flush()
    this.#into.push(this.#run(look, [node]))
  }
  #put(...nodes: readonly Element[]): void {
    this.#settle()
    this.#flush()
    this.#into.push(...nodes)
  }
  #inside(parent: Element, look: OdtTextLook): void {
    for (const node of parent.children) {
      if (typeof node === 'string') this.#text(node, look)
      else if (!silent.has(node.name)) this.#one(node, look)
    }
  }
  #one(e: Element, look: OdtTextLook): void {
    const { scope, note } = this.#host
    switch (e.name) {
      case 'text:span':
        this.#inside(e, scope.text(e.attributes['text:style-name'], look))
        return
      case 'text:a':
      case 'draw:a':
        this.#link(e, scope.text(e.attributes['text:style-name'], look))
        return
      case 'text:s': {
        const count = e.attributes['text:c'] ?? '1'
        if (!/^\d{1,5}$/.test(count)) badOdt('Invalid repeated space')
        this.#settle()
        this.#add(' '.repeat(Number(count)), look)
        return
      }
      case 'text:tab':
        this.#node(element('w:tab'), look)
        return
      case 'text:line-break':
        this.#node(element('w:br'), look)
        return
      case 'text:page-number':
      case 'text:page-count': {
        const code = e.name === 'text:page-number' ? 'PAGE' : 'NUMPAGES'
        const inner = new OdtInline(this.#host)
        inner.#inside(e, look)
        inner.#flush()
        this.#put(element('w:fldSimple', { 'w:instr': ` ${code} ` }, inner.children))
        return
      }
      case 'text:bookmark':
      case 'text:bookmark-start':
        this.#mark(e.attributes['text:name'] ?? '')
        return
      case 'text:bookmark-end':
        return
      case 'text:note':
        if (this.#host.footnote === undefined) note('Notes inside headers, footers and notes were left out.')
        else this.#put(this.#host.footnote(e))
        return
      case 'office:annotation':
        note('Comments were left out.')
        return
      case 'draw:frame':
        this.#frame(e)
        return
      case 'text:script':
      case 'office:event-listeners':
        note('Scripts were left out.')
        return
      default:
        if (e.name.startsWith('draw:')) note(objects)
        else if (!e.name.startsWith('form:') && !e.name.startsWith('svg:')) this.#inside(e, look)
    }
  }
  #mark(name: string): void {
    if (name === '') return
    const id = this.#host.bookmark(name)
    this.#flush()
    this.#into.push(
      element('w:bookmarkStart', { 'w:id': id, 'w:name': name.slice(0, 40) }),
      element('w:bookmarkEnd', { 'w:id': id }),
    )
  }
  #frame(e: Element): void {
    const box = child(e, 'draw:text-box'),
      picture = this.#host.pictures.run(e, this.#host.to)
    if (picture !== undefined) this.#put(picture)
    else if (box !== undefined) {
      this.#host.note('Text boxes were placed after their paragraph.')
      this.#boxes.push(...elementsOf(box))
    } else if (!this.#host.pictures.has(e)) this.#host.note(objects)
  }
  #link(e: Element, look: OdtTextLook): void {
    const target = e.attributes['xlink:href'] ?? '',
      place = /^#([^|]+)$/.exec(target)?.[1]
    if (place === undefined && !mayOpen(target)) {
      this.#host.note('Links that are not web, mail or bookmark links were turned into text.')
      this.#inside(e, look)
      return
    }
    this.#settle()
    this.#flush()
    const outer = this.#into,
      inner: Element[] = []
    this.#into = inner
    this.#inside(e, look)
    this.#flush()
    this.#into = outer
    if (inner.length === 0) return
    outer.push(
      element(
        'w:hyperlink',
        place === undefined
          ? { 'r:id': this.#host.to.relate(relationTypes.hyperlink, target, true), 'w:history': '1' }
          : { 'w:anchor': place.slice(0, 40), 'w:history': '1' },
        inner,
      ),
    )
  }
}
