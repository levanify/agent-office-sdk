import { elementsOf, textOf, type Element } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { fieldName } from '../model/inline.ts'
import { namedLosses, type NamedLoss } from './copy-losses.data.ts'
import { isOwnControl } from './shown-blocks.ts'

const switchedOff: ReadonlySet<string | undefined> = new Set(['0', 'false', 'off', 'none', 'nil']),
  named: ReadonlySet<string> = new Set(['w:pStyle', 'w:rStyle', 'w:tblStyle']),
  keptFields: ReadonlySet<string> = new Set(['', 'PAGE', 'NUMPAGES', 'HYPERLINK'])
const otherFields = 'Contents lists, references and other fields became plain text.'
const isLost = (e: Element, { usual = [], attributes }: NamedLoss): boolean => {
  const said = e.attributes['w:val']
  return attributes === undefined
    ? !switchedOff.has(said) && !usual.includes(said ?? '') && e.attributes['w:w'] !== '0'
    : attributes.some((name) => ![undefined, ...usual].includes(e.attributes[name]))
}
class LossFinder {
  readonly #byName = new Map<string, NamedLoss[]>()
  readonly #found = new Set<string>()
  readonly #codes: string[] = []
  readonly styles = new Set<string>()
  constructor(isFull: boolean) {
    for (const loss of namedLosses)
      if (isFull || loss.fullOnly !== true)
        for (const name of loss.names) this.#byName.set(name, [...(this.#byName.get(name) ?? []), loss])
  }
  get notes(): readonly string[] {
    return [...this.#found]
  }
  add(says: string): void {
    this.#found.add(says)
  }
  look(e: Element, only?: ReadonlySet<string>): void {
    if (only === undefined || only.has(e.name)) {
      for (const loss of this.#byName.get(e.name) ?? []) if (isLost(e, loss)) this.add(loss.says)
      if (named.has(e.name)) this.styles.add(e.attributes['w:val'] ?? '')
      this.#field(e)
    }
    const own = e.name === 'w:sdt' && isOwnControl(e)
    for (const inside of elementsOf(e)) {
      if (own && inside.name === 'w:sdtPr') continue
      if (e.name === 'w:pPr' && inside.name === 'w:rPr') continue
      this.look(inside, only)
    }
  }
  #field(e: Element): void {
    if (e.name === 'w:fldSimple') this.#told(e.attributes['w:instr'] ?? '')
    else if (e.name === 'w:instrText') this.#codes.push((this.#codes.pop() ?? '') + textOf(e))
    else if (e.name === 'w:fldChar') {
      if (e.attributes['w:fldCharType'] === 'begin') this.#codes.push('')
      else if (e.attributes['w:fldCharType'] === 'end') this.#told(this.#codes.pop() ?? '')
    }
  }
  #told(code: string): void {
    const name = fieldName(code)
    if (!keptFields.has(name) && !name.startsWith('FORM')) this.add(otherFields)
  }
}
export function lossesIn(doc: DocReader, shown: DocReader, isFull: boolean): readonly string[] {
  const finder = new LossFinder(isFull),
    from = isFull ? doc : shown
  for (const story of from.stories) finder.look(story.container)
  const page = from.tree(from.main)
  if (page !== undefined) finder.look(page, new Set(['w:background']))
  for (const [kind, names] of [
    [
      'settings',
      ['w:mirrorMargins', 'w:bookFoldPrinting', 'w:bookFoldRevPrinting', 'w:numFmt', 'w:numStart', 'w:numRestart'],
    ],
    ['numbering', ['w:lvlPicBulletId']],
  ] as const) {
    const path = shown.related(kind),
      root = path === undefined ? undefined : shown.tree(path)
    if (root !== undefined) finder.look(root, new Set(names))
  }
  const { sheet } = from.formatting,
    layers = new Set([...finder.styles].flatMap((id) => sheet.chain(id)))
  for (const style of layers) finder.look(style.element)
  for (const story of isFull ? [] : doc.stories)
    for (const e of elementsOf(story.container)) if (e.name === 'w:altChunk') finder.look(e)
  if (isFull) {
    if (/macroEnabled/.test(doc.part(doc.main)?.type ?? '')) finder.add('Macros were left out.')
    if (doc.paths.some((path) => /obfuscatedFont/.test(doc.part(path)?.type ?? '')))
      finder.add('Embedded fonts were left out.')
  }
  return finder.notes
}
