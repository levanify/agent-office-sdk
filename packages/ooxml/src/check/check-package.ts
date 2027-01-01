import { Result } from 'effect'
import type { OfficePackage } from '../package/office-package.ts'
import { attempt } from '../xml/attempt.ts'
import { canonicalXml } from '../xml/canonical.ts'
import { BrokenXml } from '../xml/damage.ts'
import { elementEnd } from '../xml/element-end.ts'
import type { Element } from '../xml/element.ts'
import { readXml } from '../xml/read.ts'
import { checkChart, checkNewerChart } from './chart-rules.ts'
import { checkDeck } from './deck-rules.ts'
import { checkDocument } from './document-rules.ts'
import { checkAnchors, checkShapeIds } from './drawing-rules.ts'
import { OrderCheck } from './element-order.ts'
import { found, type Fault, type Found } from './fault.ts'
import { gainedFaults } from './gained-faults.ts'
import { checkRelations, checkUsed, relationName } from './package-relations.ts'
import { checkPrefixes } from './undeclared-prefixes.ts'
import { checkWorkbook } from './workbook-rules.ts'

interface ReadPart {
  readonly tree: Element
  readonly text: string
}
class ReadParts {
  readonly #pkg: OfficePackage
  readonly #read = new Map<string, ReadPart | string>()
  constructor(pkg: OfficePackage) {
    this.#pkg = pkg
  }
  readonly at = (path: string): ReadPart | undefined => {
    const part = this.#part(path)
    return typeof part === 'string' ? undefined : part
  }
  readonly broken = (path: string): string | undefined => {
    const part = this.#part(path)
    return typeof part === 'string' ? part : undefined
  }
  #part(path: string): ReadPart | string | undefined {
    const known = this.#read.get(path),
      raw = known === undefined ? this.#pkg.text(path) : undefined
    if (known !== undefined || raw === undefined) return known
    const made = readPart(raw)
    this.#read.set(path, made)
    return made
  }
}
function readPart(raw: string): ReadPart | string {
  const read = attempt(() => {
    const text = canonicalXml(raw),
      from = text.includes('<worksheet') ? text.search(/<sheetData[\s>]/) : -1,
      to = from < 0 ? -1 : elementEnd(text, from) - '</sheetData>'.length
    return { text, tree: readXml(to < 0 ? text : `${text.slice(0, from)}<sheetData>${text.slice(to)}`) }
  }, BrokenXml)
  return Result.isSuccess(read) ? read.success : read.failure.message
}
const isXml = (path: string): boolean => /\.(xml|rels)$/.test(path)
const sameBytes = (a: Uint8Array | undefined, b: Uint8Array | undefined): boolean =>
  a !== undefined && b !== undefined && a.length === b.length && a.every((n, i) => n === b[i])

function faultsIn(pkg: OfficePackage, unchanged: (path: string) => boolean): readonly Fault[] {
  const parts = new ReadParts(pkg),
    faults: Fault[] = [],
    add = (part: string, list: readonly Found[]): void => {
      for (const f of list) faults.push({ ...f, part })
    }
  for (const path of pkg.paths) {
    if (!isXml(path) || unchanged(path)) continue
    const broken = parts.broken(path),
      part = parts.at(path)
    if (broken !== undefined) add(path, [found('broken xml', path, broken)])
    if (part !== undefined) add(path, checkPrefixes(part.tree))
    if (part === undefined || path.endsWith('.rels') || path === '[Content_Types].xml') continue
    const type = pkg.contentType(path) ?? ''
    add(path, [
      ...OrderCheck.of(part.tree, /spreadsheetml/.test(type) ? 's' : ''),
      ...checkUsed(pkg, path, part.text),
      ...(part.tree.name === 'c:chartSpace' ? checkChart(part.tree) : []),
      ...(part.tree.name === 'cx:chartSpace'
        ? checkNewerChart(part.tree, new Set(pkg.relations(path).map(relationName)))
        : []),
      ...(part.tree.name === 'xdr:wsDr' || part.tree.name === 'p:sld'
        ? [...checkShapeIds(part.tree), ...checkAnchors(part.tree)]
        : []),
    ])
  }
  if (faults.some((f) => f.kind === 'broken xml' && (f.part.endsWith('.rels') || f.part === '[Content_Types].xml')))
    return faults
  faults.push(...checkRelations(pkg))
  const main = pkg.relations('').find((r) => relationName(r) === 'officeDocument')?.target
  if (main === undefined || !pkg.has(main))
    return [
      ...faults,
      { part: '', ...found('missing part', 'officeDocument', 'The package does not say where its main part is') },
    ]
  const type = pkg.contentType(main) ?? ''
  if (/spreadsheetml|ms-excel/.test(type)) return [...faults, ...checkWorkbook(pkg, main, parts.at, unchanged)]
  if (/presentationml|ms-powerpoint/.test(type)) return [...faults, ...checkDeck(pkg, main, parts.at)]
  return /wordprocessingml|ms-word/.test(type)
    ? [...faults, ...checkDocument(pkg, main, parts.at)]
    : [...faults, { part: main, ...found('wrong content type', main, 'This is no workbook, deck or document') }]
}
export function checkPackage(pkg: OfficePackage, before?: OfficePackage): readonly Fault[] {
  if (before === undefined) return faultsIn(pkg, () => false)
  const same = new Map<string, boolean>()
  const unchanged = (path: string): boolean => {
    const known = same.get(path) ?? sameBytes(pkg.bytes(path), before.bytes(path))
    same.set(path, known)
    return known
  }
  const now = faultsIn(pkg, unchanged)
  if (now.length === 0) return now
  const { fresh, spread } = gainedFaults(
    now,
    faultsIn(before, () => false),
  )
  return [...fresh, ...spread]
}
