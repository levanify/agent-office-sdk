import { canonicalXml, checkWhole, NotAnOfficeFile, OfficePackage, readXml, type Element, type Relation } from '@office/ooxml'

const kindOf = (relation: Relation): string => relation.type.slice(relation.type.lastIndexOf('/') + 1)
const standOnce: ReadonlySet<string> = new Set(['sheets', 'definedNames', 'sheetData', 'mergeCells', 'dataValidations', 'hyperlinks', 'drawing', 'legacyDrawing', 'tableParts'])
export class OpenedFile {
  readonly parts: OfficePackage
  readonly workbook: string
  readonly #texts = new Map<string, string>()
  constructor(parts: OfficePackage) {
    this.parts = parts
    const main = parts.relations('').find((r) => kindOf(r) === 'officeDocument')
    if (main === undefined || !parts.has(main.target)) throw new NotAnOfficeFile('This file does not say where its main part is')
    const type = parts.contentType(main.target) ?? ''
    if (/sheet\.binary/.test(type)) throw new NotAnOfficeFile('This is a binary workbook (.xlsb). Save it as .xlsx')
    if (!/spreadsheetml|ms-excel/.test(type)) throw new NotAnOfficeFile('This is an Office file, and not a workbook')
    this.workbook = main.target
  }
  text(path: string): string | undefined {
    const known = this.#texts.get(path)
    if (known !== undefined) return known
    const raw = this.parts.text(path)
    if (raw === undefined) return undefined
    const text = canonicalXml(raw)
    checkWhole(text, standOnce)
    this.#texts.set(path, text)
    return text
  }
  tree(path: string): Element | undefined {
    const text = this.text(path)
    return text === undefined ? undefined : readXml(text)
  }
  forget(path: string): void { this.#texts.delete(path) }
  related(path: string, kind: string): readonly Relation[] { return this.parts.relations(path).filter((r) => kindOf(r) === kind && (r.external || this.parts.has(r.target))) }
  one(path: string, kind: string): string | undefined { return this.related(path, kind).find((r) => !r.external)?.target }
  everyPart(): ReadonlyMap<string, string> {
    const found = new Map<string, string>(), queue: { readonly path: string; readonly kind: string }[] = [{ path: '', kind: '' }]
    for (let next = queue.pop(); next !== undefined; next = queue.pop()) {
      for (const r of this.parts.relations(next.path)) {
        if (r.external || found.has(r.target) || !this.parts.has(r.target)) continue
        found.set(r.target, kindOf(r))
        queue.push({ path: r.target, kind: kindOf(r) })
      }
    }
    return found
  }
}
export const relationKind = kindOf
