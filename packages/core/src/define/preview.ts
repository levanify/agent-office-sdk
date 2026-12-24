import type { ArtifactKind } from './file-formats.ts'

export const previewKinds = ['pdf'] as const satisfies readonly ArtifactKind[]
export type PreviewKind = (typeof previewKinds)[number]
export interface PreviewWords {
  readonly kind: PreviewKind
  readonly says: string
  readonly limits: string
}
const known = (kind: string): PreviewKind | undefined => previewKinds.find((preview) => preview === kind)
export const isPreview = (kind: string): boolean => known(kind) !== undefined
export const previewMeaning =
  'Preview means you can use it now, but it may change without our compatibility promise. Do not keep important files in it yet.'
const words: Readonly<Record<PreviewKind, Omit<PreviewWords, 'kind'>>> = {
  pdf: {
    says: 'PDF editing is in preview',
    limits:
      'Known limits: in our check of 400 ordinary PDFs, all opened and their first page was displayed, and 48 of 50 trial changes to a line of text worked. Scanned pages have no text to edit. Text in Chinese, Thai, Hindi, Hebrew and some other scripts can often not be changed. Changing a signed PDF makes its signature invalid. Watermarks, page numbers, Bates numbers and layers work only in simple PDFs.',
  },
}
export function previewOf(kind: string): PreviewWords | undefined {
  const preview = known(kind)
  return preview === undefined ? undefined : { kind: preview, ...words[preview] }
}
export const previewsIn = (installed: Pick<ReadonlyMap<string, unknown>, 'has'>): readonly PreviewWords[] =>
  previewKinds.filter((kind) => installed.has(kind)).map((kind) => ({ kind, ...words[kind] }))
