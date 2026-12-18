import { z } from 'zod'
import { Address, Amount, ArtifactId, lastingId, Place, record, Revision, UserText, lastingText } from '@office/core'

export const LineId = lastingId('LineId', 'l_')
export type LineId = z.infer<typeof LineId>
export const RemarkId = lastingId('RemarkId', 'r_')
export type RemarkId = z.infer<typeof RemarkId>
export const LastingPlace = lastingText('LastingPlace', 500)
export const LastingMark = lastingText('LastingMark', 500)
export const Source = record({ artifact: ArtifactId, address: LastingPlace, place: LastingPlace, at: Amount, mark: LastingMark })
export const Content = z.discriminatedUnion('kind', [
  record({ kind: z.literal('text'), text: UserText }),
  record({ kind: z.literal('number'), number: Amount }),
  record({ kind: z.literal('linked'), number: Amount, source: Source }),
])
export type Content = z.infer<typeof Content>
export const Remark = record({ id: RemarkId, line: LineId, text: UserText, secret: z.boolean(), by: UserText, from: ArtifactId.nullable() })
export type Remark = z.infer<typeof Remark>
export const Saved = z.object({ order: z.array(LineId), lines: z.array(z.tuple([LineId, Content])), remarks: z.array(Remark), total: z.number(), day: z.string() })
export type Results = { readonly total: number; readonly day: string }
export const Results = z.object({ total: z.number(), day: z.string() }).readonly()

export interface NotesReader {
  readonly order: readonly LineId[]
  readonly lines: ReadonlyMap<LineId, Content>
  readonly remarks: ReadonlyMap<RemarkId, Remark>
  readonly results: Results
}
export class Notes implements NotesReader {
  readonly #order: LineId[]
  readonly #lines: Map<LineId, Content>
  readonly #remarks: Map<RemarkId, Remark>
  #results: Results
  constructor(saved: z.infer<typeof Saved>) {
    this.#order = saved.order
    this.#lines = new Map(saved.lines)
    this.#remarks = new Map(saved.remarks.map((r) => [r.id, r]))
    this.#results = { total: saved.total, day: saved.day }
  }
  get order(): readonly LineId[] { return this.#order }
  get lines(): ReadonlyMap<LineId, Content> { return this.#lines }
  get remarks(): ReadonlyMap<RemarkId, Remark> { return this.#remarks }
  get results(): Results { return this.#results }
  put(id: LineId, content: Content): void { this.#lines.set(id, content) }
  insert(id: LineId, after: LineId | 'start', content: Content): void { this.#order.splice(after === 'start' ? 0 : this.#order.indexOf(after) + 1, 0, id); this.#lines.set(id, content) }
  remove(id: LineId): void { this.#order.splice(this.#order.indexOf(id), 1); this.#lines.delete(id) }
  remark(remark: Remark): void { this.#remarks.set(remark.id, remark) }
  unremark(id: RemarkId): void { this.#remarks.delete(id) }
  show(results: Results): void { this.#results = results }
}
export const worth = (content: Content): number => (content.kind === 'text' ? 0 : content.number)
export const totalOf = (file: NotesReader): number => file.order.reduce((sum, id) => { const c = file.lines.get(id); return c === undefined ? sum : sum + worth(c) }, 0)
export const shownText = (content: Content): string => (content.kind === 'text' ? content.text : String(content.number))
export const totalPlace = Place.parse('total')
export const addressFrom = (text: string): Address => Address.parse(text)
export const bytesOf = (file: NotesReader, remarks: readonly Remark[] = [...file.remarks.values()]): Uint8Array =>
  new TextEncoder().encode(JSON.stringify({ order: file.order, lines: [...file.lines], remarks, total: file.results.total, day: file.results.day }))
export const notesFrom = (bytes: Uint8Array): Notes => new Notes(Saved.parse(JSON.parse(new TextDecoder().decode(bytes))))
export const revisionOf = (n: number): number => Revision.parse(n)
