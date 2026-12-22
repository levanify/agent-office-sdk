import {
  at,
  attribute,
  childrenOf,
  element,
  inserted,
  numberAt,
  textOf,
  withAttributes,
  withChild,
  withChildren,
  writeXml,
  type Element,
} from '@office/ooxml'
import type { ChangedPackage } from './changed-package.ts'
import type { OpenedFile } from './opened-file.ts'
import { contentTypes } from './part-kinds.data.ts'
import { richIndices } from './rich-errors.ts'
import { metadataOrder } from './write-properties.ts'

const rich = 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata'
const kind = 'XLRICHVALUE'
type RichError = readonly [13] | readonly [8, number, number]
const fields = { 13: ['errorType'], 8: ['errorType', 'colOffset', 'rwOffset'] } as const

function appended(parent: Element, child: string, added: readonly Element[]): Element {
  const counted = withAttributes(parent, { count: childrenOf(parent, child).length + added.length })
  const position = parent.children.findIndex(
    (c) => typeof c !== 'string' && (c.name === 'extLst' || c.name.endsWith(':extLst')),
  )
  const end = position === -1 ? parent.children.length : position
  return withChildren(counted, [...parent.children.slice(0, end), ...added, ...parent.children.slice(end)])
}

function matches(structure: Element, columns: readonly string[]): boolean {
  const keys = childrenOf(structure, 'xlrd:k')
  return (
    attribute(structure, 't') === '_error' &&
    keys.length === columns.length &&
    columns.every((field, i) => attribute(keys[i], 'n') === field && attribute(keys[i], 't') === 'i')
  )
}

export class RichErrors {
  readonly #file: OpenedFile
  readonly #structures: Element
  readonly #values: Element
  readonly #known = new Map<string, number>()
  readonly #added: RichError[] = []
  readonly #offset: number

  constructor(file: OpenedFile, metadata: Element) {
    this.#file = file
    const structures = file.one(file.workbook, 'rdRichValueStructure'),
      values = file.one(file.workbook, 'rdRichValue')
    this.#structures =
      (structures === undefined ? undefined : file.tree(structures)) ??
      element('xlrd:rvStructures', { 'xmlns:xlrd': rich })
    this.#values =
      (values === undefined ? undefined : file.tree(values)) ?? element('xlrd:rvData', { 'xmlns:xlrd': rich })
    this.#offset = childrenOf(at(metadata, 'valueMetadata'), 'bk').length
    const records = childrenOf(this.#values, 'xlrd:rv'),
      forms = childrenOf(this.#structures, 'xlrd:s')
    for (const [mark, index] of richIndices(metadata)) {
      const record = records[index],
        form = forms[numberAt(record, 's') ?? -1]
      if (form === undefined) continue
      const values = childrenOf(record, 'xlrd:v').map(textOf)
      const [code] = values
      if (code !== '8' && code !== '13') continue
      if (matches(form, fields[code]) && values.length === fields[code].length) this.#known.set(values.join(':'), mark)
    }
  }

  mark(error: RichError): number {
    const key = error.join(':'),
      existing = this.#known.get(key)
    if (existing !== undefined) return existing
    this.#added.push(error)
    const mark = this.#offset + this.#added.length
    this.#known.set(key, mark)
    return mark
  }

  write(out: ChangedPackage, tree: Element): Element {
    if (this.#added.length === 0) return tree
    const forms = childrenOf(this.#structures, 'xlrd:s')
    const added: Element[] = []
    const indices = new Map<number, number>()
    const records = this.#added.map((values) => {
      const code = values[0]
      let index = indices.get(code)
      if (index === undefined) {
        const columns = fields[code]
        index = forms.findIndex((form) => matches(form, columns))
        if (index < 0) {
          index = forms.length + added.length
          const keys = columns.map((n) => element('xlrd:k', { n, t: 'i' }))
          added.push(element('xlrd:s', { t: '_error' }, keys))
        }
        indices.set(code, index)
      }
      return element(
        'xlrd:rv',
        { s: index },
        values.map((n) => element('xlrd:v', {}, [String(n)])),
      )
    })
    if (added.length > 0)
      this.#writePart(out, 'rdRichValueStructure', 'rdrichvaluestructure', appended(this.#structures, 'xlrd:s', added))
    this.#writePart(out, 'rdRichValue', 'rdrichvalue', appended(this.#values, 'xlrd:rv', records))
    if (this.#file.one(this.#file.workbook, 'rdRichValueTypes') === undefined) {
      this.#writePart(out, 'rdRichValueTypes', 'rdRichValueTypes', element('rvTypesInfo', { xmlns: rich + '2' }))
    }
    return this.#marked(tree, childrenOf(this.#values, 'xlrd:rv').length)
  }

  #writePart(
    out: ChangedPackage,
    relation: 'rdRichValue' | 'rdRichValueStructure' | 'rdRichValueTypes',
    name: string,
    part: Element,
  ): void {
    const book = this.#file.workbook,
      here = this.#file.one(book, relation),
      wanted = 'xl/richData/' + name
    const path = here ?? (out.has(wanted + '.xml') ? out.freePath(wanted + '#.xml') : wanted + '.xml')
    out.write(path, writeXml(part), contentTypes[relation])
    if (here === undefined) out.relate(book, relation, path)
  }

  #marked(tree: Element, first: number): Element {
    const types = at(tree, 'metadataTypes') ?? element('metadataTypes')
    const entries = childrenOf(types, 'metadataType'),
      found = entries.findIndex((t) => attribute(t, 'name') === kind)
    const type = found < 0 ? entries.length + 1 : found + 1
    let next = withAttributes(tree, { 'xmlns:xlrd': rich })
    if (found < 0) {
      const added = element('metadataType', {
        name: kind,
        minSupportedVersion: 120000,
        copy: true,
        pasteAll: true,
        pasteValues: true,
        merge: true,
        splitFirst: true,
        rowColShift: true,
        clearFormats: true,
        clearComments: true,
        assign: true,
        coerce: true,
      })
      next = withChild(next, appended(types, 'metadataType', [added]), metadataOrder)
    }
    const previous = childrenOf(next, 'futureMetadata').find((f) => attribute(f, 'name') === kind)
    const base = previous ?? element('futureMetadata', { name: kind }),
      offset = childrenOf(base, 'bk').length
    const links = this.#added.map((_, i) =>
      element('bk', {}, [
        element('extLst', {}, [
          element('ext', { uri: '{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}' }, [element('xlrd:rvb', { i: first + i })]),
        ]),
      ]),
    )
    const future = appended(base, 'bk', links)
    next =
      previous === undefined
        ? inserted(next, future, metadataOrder)
        : withChildren(
            next,
            next.children.map((item) => (item === previous ? future : item)),
          )
    const marks = this.#added.map((_, i) => element('bk', {}, [element('rc', { t: type, v: offset + i })]))
    return withChild(next, appended(at(next, 'valueMetadata') ?? element('valueMetadata'), 'bk', marks), metadataOrder)
  }
}
