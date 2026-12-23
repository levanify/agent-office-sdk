import type { ArtifactKind } from './file-formats.ts'

export const previewKinds = ['board', 'records', 'pdf'] as const satisfies readonly ArtifactKind[]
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
  board: {
    says: 'Boards are in preview',
    limits: 'Known limits: in the workspace a board has no comments panel, and it downloads only as PowerPoint slides.',
  },
  records: {
    says: 'Contact tables are in preview',
    limits:
      'Known limits: in the workspace contact tables have no comments panel, and they open and download only as a .records file.',
  },
  pdf: {
    says: 'PDF editing is in preview',
    limits:
      'Known limits: in our check of 401 ordinary PDFs, 342 opened, and none of those could be displayed, searched or edited, because compressed page content is not supported.',
  },
}
export function previewOf(kind: string): PreviewWords | undefined {
  const preview = known(kind)
  return preview === undefined ? undefined : { kind: preview, ...words[preview] }
}
export const previewsIn = (installed: Pick<ReadonlyMap<string, unknown>, 'has'>): readonly PreviewWords[] =>
  previewKinds.filter((kind) => installed.has(kind)).map((kind) => ({ kind, ...words[kind] }))
