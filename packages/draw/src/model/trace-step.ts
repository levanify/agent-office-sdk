import type { Source } from './margin.ts'

export type SourceKind = 'linked' | 'cited' | 'no_source'
export interface TraceStep {
  readonly place: string
  readonly from: string
  readonly kind?: SourceKind | 'calculated'
  readonly depth?: number
  readonly value?: string
  readonly link?: string
  readonly at?: string
  readonly pivotRow?: string
}
export const isAskedFor =
  (only: SourceKind | undefined) =>
  ({ kind }: Pick<TraceStep, 'kind'>): boolean =>
    only === undefined || kind === only
export const sourceInWords = ({ web, upload, page, quote, note, when }: Source): string =>
  [
    'A source',
    web === undefined
      ? undefined
      : `${web} as cited on ${when.slice(0, 10)}${quote === undefined ? ', without a copy of its words' : ''}`,
    upload,
    page === undefined ? undefined : `page ${page}`,
    quote === undefined ? undefined : `"${quote}"`,
    note,
  ]
    .filter((x) => x !== undefined)
    .join(', ')
export const fromLink = 'Linked from another file',
  fromNowhere = 'Typed here or in the uploaded file, without a source'
