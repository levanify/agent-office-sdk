import { Schema } from 'effect'
import {
  oneBy,
  Address,
  Amount,
  ArtifactId,
  lastingId,
  Place,
  record,
  Revision,
  UserText,
  lastingText,
} from '@office/core'

export const LineId = lastingId('LineId', 'l_')
export type LineId = typeof LineId.Type
export const RemarkId = lastingId('RemarkId', 'r_')
export type RemarkId = typeof RemarkId.Type
export const LastingPlace = lastingText('LastingPlace', 500)
export const LastingMark = lastingText('LastingMark', 500)
export const Source = record({
  artifact: ArtifactId,
  address: LastingPlace,
  place: LastingPlace,
  at: Amount,
  mark: LastingMark,
})
export const Content = oneBy('kind', [
  record({ kind: Schema.Literal('text'), text: UserText }),
  record({ kind: Schema.Literal('number'), number: Amount }),
  record({ kind: Schema.Literal('linked'), number: Amount, source: Source }),
])
export type Content = typeof Content.Type
export const Remark = record({
  id: RemarkId,
  line: LineId,
  text: UserText,
  secret: Schema.Boolean,
  by: UserText,
  from: Schema.NullOr(ArtifactId),
})
export type Remark = typeof Remark.Type
export const Saved = Schema.Struct({
  order: Schema.Array(LineId),
  lines: Schema.Array(Schema.Tuple([LineId, Content])),
  remarks: Schema.Array(Remark),
  total: Schema.Finite,
  day: Schema.String,
})
export type Results = { readonly total: number; readonly day: string }
export const Results = Schema.Struct({ total: Schema.Finite, day: Schema.String })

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
  constructor(saved: typeof Saved.Type) {
    this.#order = [...saved.order]
    this.#lines = new Map(saved.lines)
    this.#remarks = new Map(saved.remarks.map((r) => [r.id, r]))
    this.#results = { total: saved.total, day: saved.day }
  }
  get order(): readonly LineId[] {
    return this.#order
  }
  get lines(): ReadonlyMap<LineId, Content> {
    return this.#lines
  }
  get remarks(): ReadonlyMap<RemarkId, Remark> {
    return this.#remarks
  }
  get results(): Results {
    return this.#results
  }
  put(id: LineId, content: Content): void {
    this.#lines.set(id, content)
  }
  insert(id: LineId, after: LineId | 'start', content: Content): void {
    this.#order.splice(after === 'start' ? 0 : this.#order.indexOf(after) + 1, 0, id)
    this.#lines.set(id, content)
  }
  remove(id: LineId): void {
    this.#order.splice(this.#order.indexOf(id), 1)
    this.#lines.delete(id)
  }
  remark(remark: Remark): void {
    this.#remarks.set(remark.id, remark)
  }
  unremark(id: RemarkId): void {
    this.#remarks.delete(id)
  }
  show(results: Results): void {
    this.#results = results
  }
}
export const worth = (content: Content): number => (content.kind === 'text' ? 0 : content.number)
export const totalOf = (file: NotesReader): number =>
  file.order.reduce((sum, id) => {
    const c = file.lines.get(id)
    return c === undefined ? sum : sum + worth(c)
  }, 0)
export const shownText = (content: Content): string => (content.kind === 'text' ? content.text : String(content.number))
export const totalPlace = Schema.decodeUnknownSync(Place)('total')
export const addressFrom = (text: string): Address => Schema.decodeUnknownSync(Address)(text)
export const bytesOf = (file: NotesReader, remarks: readonly Remark[] = [...file.remarks.values()]): Uint8Array =>
  new TextEncoder().encode(
    JSON.stringify({
      order: file.order,
      lines: [...file.lines],
      remarks,
      total: file.results.total,
      day: file.results.day,
    }),
  )
export const notesFrom = (bytes: Uint8Array): Notes =>
  new Notes(Schema.decodeUnknownSync(Saved)(JSON.parse(new TextDecoder().decode(bytes))))
export const revisionOf = (n: number): number => Schema.decodeUnknownSync(Revision)(n)
