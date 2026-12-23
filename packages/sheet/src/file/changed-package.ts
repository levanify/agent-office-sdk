import { bytesOfText, type OfficePackage, type Relation } from '@office/ooxml'
import { OpenedFile, relationKind } from './opened-file.ts'
import { relationKinds, typesByPath } from './part-kinds.data.ts'

const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
export const sameBytes = (a: Uint8Array | undefined, b: Uint8Array | undefined): boolean =>
  a === b || (a !== undefined && b !== undefined && a.length === b.length && a.every((n, i) => n === b[i]))
const typeFor = (path: string): string | undefined => typesByPath.find(([pattern]) => pattern.test(`/${path}`))?.[1]
const ownOfChart: ReadonlySet<string> = new Set(['chartStyle', 'chartColorStyle', 'chartUserShapes'])
export class ChangedPackage {
  readonly #parts: OfficePackage
  readonly #types: ReadonlyMap<string, string>
  #changed = false
  constructor(file: OpenedFile) {
    this.#parts = file.parts.copy()
    const types = new Map<string, string>()
    for (const path of ['', ...file.everyPart().keys()])
      for (const r of file.parts.relations(path)) types.set(relationKind(r), r.type)
    this.#types = types
  }
  get changed(): boolean {
    return this.#changed
  }
  get paths(): readonly string[] {
    return this.#parts.paths
  }
  has(path: string): boolean {
    return this.#parts.has(path)
  }
  bytes(path: string): Uint8Array | undefined {
    return this.#parts.bytes(path)
  }
  text(path: string): string | undefined {
    return this.#parts.text(path)
  }
  contentType(path: string): string | undefined {
    return this.#parts.contentType(path)
  }
  relations(path: string): readonly Relation[] {
    return this.#parts.relations(path)
  }
  freePath(pattern: string): string {
    return this.#parts.freePath(pattern)
  }
  put(path: string, bytes: Uint8Array, contentType: string | undefined = typeFor(path)): void {
    if (sameBytes(this.#parts.bytes(path), bytes)) return
    this.#parts.setBytes(
      path,
      bytes,
      this.#parts.contentType(path) === undefined ? (contentType ?? 'application/octet-stream') : contentType,
    )
    this.#changed = true
  }
  write(path: string, text: string, contentType?: string): void {
    this.put(path, bytesOfText(text), contentType)
  }
  remove(path: string): void {
    if (!this.#parts.has(path)) return
    this.#parts.remove(path)
    this.#changed = true
  }
  relate(path: string, kind: string, target: string, external = false): string {
    const known = new Map(Object.entries(relationKinds)),
      type =
        kind === 'officeDocument'
          ? relationKinds.workbook
          : (this.#types.get(kind) ?? known.get(kind) ?? `${office}${kind}`),
      before = this.#parts.relations(path).length,
      id = this.#parts.relate(path, type, target, external)
    if (this.#parts.relations(path).length !== before) this.#changed = true
    return id
  }
  keepRelations(path: string, keep: (relation: Relation) => boolean): void {
    const all = this.#parts.relations(path),
      next = all.filter(keep)
    if (next.length === all.length) return
    this.#parts.setRelations(path, next)
    this.#changed = true
  }
  copy(path: string, pattern: string): string {
    const to = this.freePath(pattern),
      bytes = this.#parts.bytes(path)
    if (bytes === undefined) return path
    this.put(to, bytes, this.#parts.contentType(path))
    for (const r of this.#parts.relations(path)) {
      const own = ownOfChart.has(relationKind(r))
        ? this.copy(r.target, r.target.replace(/(?<!\d)\d*(\.\w+)$/, '#$1'))
        : r.target
      this.#parts.setRelations(to, [...this.#parts.relations(to), { ...r, target: own }])
    }
    return to
  }
  removeUnreachable(before: ReadonlySet<string>): void {
    const now = new OpenedFile(this.#parts).everyPart()
    for (const path of before) if (!now.has(path)) this.remove(path)
  }
  save(): Uint8Array {
    return this.#parts.save(1)
  }
}
