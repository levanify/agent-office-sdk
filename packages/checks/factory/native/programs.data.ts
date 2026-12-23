export type Program = 'Excel' | 'PowerPoint' | 'Word'
export type OtherEnding = 'doc' | 'odt' | 'rtf' | 'xls' | 'xlsb' | 'ods'
export interface ProgramFacts {
  readonly id: string
  readonly ending: 'xlsx' | 'pptx' | 'docx'
  readonly owner: string
  readonly savesOver: boolean
}
export const programs: Readonly<Record<Program, ProgramFacts>> = {
  Excel: { id: 'com.microsoft.Excel', ending: 'xlsx', owner: 'Microsoft Excel', savesOver: false },
  PowerPoint: { id: 'com.microsoft.Powerpoint', ending: 'pptx', owner: 'Microsoft PowerPoint', savesOver: true },
  Word: { id: 'com.microsoft.Word', ending: 'docx', owner: 'Microsoft Word', savesOver: true },
}
