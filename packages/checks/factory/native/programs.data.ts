export type Program = 'Excel' | 'PowerPoint' | 'Word'
export interface ProgramFacts {
  readonly id: string
  readonly ending: 'xlsx' | 'pptx' | 'docx'
  readonly owner: string
}
export const programs: Readonly<Record<Program, ProgramFacts>> = {
  Excel: { id: 'com.microsoft.Excel', ending: 'xlsx', owner: 'Microsoft Excel' },
  PowerPoint: { id: 'com.microsoft.Powerpoint', ending: 'pptx', owner: 'Microsoft PowerPoint' },
  Word: { id: 'com.microsoft.Word', ending: 'docx', owner: 'Microsoft Word' },
}
