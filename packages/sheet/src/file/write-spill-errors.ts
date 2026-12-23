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
import { writeEscaped } from './escaped-text.ts'
import type { OpenedFile } from './opened-file.ts'
import { contentTypes } from './part-kinds.data.ts'
import { richIndices } from './rich-errors.ts'
import { metadataOrder } from './write-properties.ts'

const rich = 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata'
const kind = 'XLRICHVALUE'
const forms = {
  13: { kind: '_error', fields: [['errorType', 'i']] },
  8: {
    kind: '_error',
    fields: [
      ['errorType', 'i'],
      ['colOffset', 'i'],
      ['rwOffset', 'i'],
    ],
  },
  picture: {
    kind: '_localImage',
    fields: [
      ['_rvRel:LocalImageIdentifier', 'i'],
      ['CalcOrigin', 'i'],
      ['Text', 's'],
    ],
  },
} as const
type FormName = keyof typeof forms
interface RichCell {
  readonly form: FormName
  readonly values: readonly string[]
}
const typedIn = 5
const formNames = [13, 8, 'picture'] as const

function appended(parent: Element, child: string, added: readonly Element[]): Element {
  const counted = withAttributes(parent, { count: childrenOf(parent, child).length + added.length })
  const position = parent.children.findIndex(
    (c) => typeof c !== 'string' && (c.name === 'extLst' || c.name.endsWith(':extLst')),
  )
  const end = position === -1 ? parent.children.length : position
  return withChildren(counted, [...parent.children.slice(0, end), ...added, ...parent.children.slice(end)])
}

function matches(structure: Element, name: FormName): boolean {
  const keys = childrenOf(structure, 'xlrd:k'),
    { kind: type, fields } = forms[name]
  return (
    attribute(structure, 't') === type &&
    keys.length === fields.length &&
    fields.every(([field, holds], i) => attribute(keys[i], 'n') === field && attribute(keys[i], 't') === holds)
  )
}
const keyOf = ({ form, values }: RichCell): string => JSON.stringify([form, ...values])

export class RichErrors {
  readonly #file: OpenedFile
  readonly #structures: Element
  readonly #values: Element
  readonly #known = new Map<string, number>()
  readonly #added: RichCell[] = []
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
      known = childrenOf(this.#structures, 'xlrd:s')
    for (const [mark, index] of richIndices(metadata)) {
      const record = records[index],
        structure = known[numberAt(record, 's') ?? -1]
      if (structure === undefined) continue
      const values = childrenOf(record, 'xlrd:v').map(textOf),
        form = formNames.find(
          (name) =>
            matches(structure, name) &&
            values.length === forms[name].fields.length &&
            (name === 'picture' || values[0] === String(name)),
        )
      if (form !== undefined) this.#known.set(keyOf({ form, values }), mark)
    }
  }

  calculation(): number {
    return this.#mark({ form: 13, values: ['13'] })
  }
  blocked(across: number, down: number): number {
    return this.#mark({ form: 8, values: ['8', String(across), String(down)] })
  }
  picture(slot: number, about: string): number {
    return this.#mark({ form: 'picture', values: [String(slot), String(typedIn), writeEscaped(about)] })
  }
  #mark(cell: RichCell): number {
    const key = keyOf(cell),
      existing = this.#known.get(key)
    if (existing !== undefined) return existing
    this.#added.push(cell)
    const mark = this.#offset + this.#added.length
    this.#known.set(key, mark)
    return mark
  }

  write(out: ChangedPackage, tree: Element): Element {
    if (this.#added.length === 0) return tree
    const structures = childrenOf(this.#structures, 'xlrd:s')
    const added: Element[] = []
    const indices = new Map<FormName, number>()
    const records = this.#added.map(({ form, values }) => {
      let index = indices.get(form)
      if (index === undefined) {
        const { kind: type, fields } = forms[form]
        index = structures.findIndex((structure) => matches(structure, form))
        if (index < 0) {
          index = structures.length + added.length
          const keys = fields.map(([n, t]) => element('xlrd:k', { n, t }))
          added.push(element('xlrd:s', { t: type }, keys))
        }
        indices.set(form, index)
      }
      return element(
        'xlrd:rv',
        { s: index },
        values.map((value) => element('xlrd:v', {}, [value])),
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
