import type { Element, Relation } from '@office/ooxml'

export type PartContent =
  { readonly kind: 'tree'; readonly tree: Element } | { readonly kind: 'bytes'; readonly bytes: Uint8Array }
export interface Part {
  readonly type: string
  readonly relations: readonly Relation[]
  readonly content: PartContent
}
export type OriginalPart = Uint8Array

const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
export const relationTypes = {
  styles: `${office}/styles`,
  numbering: `${office}/numbering`,
  settings: `${office}/settings`,
  footnotes: `${office}/footnotes`,
  endnotes: `${office}/endnotes`,
  header: `${office}/header`,
  footer: `${office}/footer`,
  theme: `${office}/theme`,
  image: `${office}/image`,
  hyperlink: `${office}/hyperlink`,
  comments: `${office}/comments`,
  customXml: `${office}/customXml`,
  core: 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
  fontTable: `${office}/fontTable`,
  document: `${office}/officeDocument`,
  core: 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
  chart: `${office}/chart`,
  glossary: `${office}/glossaryDocument`,
  commentsExtended: 'http://schemas.microsoft.com/office/2011/relationships/commentsExtended',
  commentsIds: 'http://schemas.microsoft.com/office/2016/09/relationships/commentsIds',
  commentsExtensible: 'http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible',
} as const
const word = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
export const contentTypes = {
  document: `${word}.document.main+xml`,
  styles: `${word}.styles+xml`,
  numbering: `${word}.numbering+xml`,
  settings: `${word}.settings+xml`,
  footnotes: `${word}.footnotes+xml`,
  endnotes: `${word}.endnotes+xml`,
  header: `${word}.header+xml`,
  footer: `${word}.footer+xml`,
  comments: `${word}.comments+xml`,
  glossary: `${word}.document.glossary+xml`,
  commentsExtended: `${word}.commentsExtended+xml`,
  theme: 'application/vnd.openxmlformats-officedocument.theme+xml',
  core: 'application/vnd.openxmlformats-package.core-properties+xml',
} as const
export const namespaces = {
  w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  pic: 'http://schemas.openxmlformats.org/drawingml/2006/picture',
  w14: 'http://schemas.microsoft.com/office/word/2010/wordml',
  w15: 'http://schemas.microsoft.com/office/word/2012/wordml',
  mc: 'http://schemas.openxmlformats.org/markup-compatibility/2006',
} as const
export const declared = (...prefixes: readonly (keyof typeof namespaces)[]): Readonly<Record<string, string>> =>
  Object.fromEntries(prefixes.map((p) => [`xmlns:${p}`, namespaces[p]]))
export const treeIn = (part: Part | undefined): Element | undefined =>
  part?.content.kind === 'tree' ? part.content.tree : undefined
export class RelationIndex {
  readonly #known = new WeakMap<Part['relations'], ReadonlyMap<string, Relation>>()
  find(part: Part | undefined, id: string | undefined): Relation | undefined {
    if (part === undefined || id === undefined) return undefined
    const { relations } = part,
      known = this.#known.get(relations) ?? new Map(relations.toReversed().map((r) => [r.id, r] as const))
    this.#known.set(relations, known)
    return known.get(id)
  }
}
