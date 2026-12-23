import { frozen } from './refusal.ts'

export const fileKinds = ['spreadsheet', 'deck', 'document'] as const
export const artifactKinds = [...fileKinds, 'board', 'records', 'pdf'] as const
export type ArtifactKind = (typeof artifactKinds)[number]
export const kinds = [...artifactKinds, 'folder'] as const
export type FileKind = (typeof fileKinds)[number]

export const fileFormats = frozen({
  spreadsheet: {
    title: 'Spreadsheet',
    icon: 'sheet',
    office: 'Excel file',
    csv: true,
    endings: ['xlsx', 'xlsm', 'xltx', 'csv', 'tsv', 'ods', 'xls', 'xlsb'],
  },
  deck: {
    title: 'Deck',
    icon: 'deck',
    office: 'PowerPoint file',
    csv: false,
    endings: ['pptx', 'potx', 'ppsx', 'pptm', 'potm', 'ppsm', 'ppt'],
  },
  document: {
    title: 'Document',
    icon: 'doc',
    office: 'Word file',
    csv: false,
    endings: ['docx', 'docm', 'dotx', 'dotm', 'doc', 'odt'],
  },
} as const satisfies Record<
  FileKind,
  {
    readonly title: string
    readonly icon: string
    readonly office: string
    readonly csv: boolean
    readonly endings: readonly string[]
  }
>)
export function fileKindForName(name: string): FileKind | undefined {
  const dot = name.lastIndexOf('.')
  if (dot < 0) return undefined
  const ending = name.slice(dot + 1).toLowerCase()
  return fileKinds.find((kind) => fileFormats[kind].endings.some((item) => item === ending))
}
