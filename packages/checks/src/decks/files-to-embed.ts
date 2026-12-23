import { OfficePackage } from '@office/ooxml'

const office = 'application/vnd.openxmlformats-officedocument.'
const relation = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument'
const kinds = {
  xlsx: { path: 'xl/workbook.xml', type: `${office}spreadsheetml.sheet.main+xml`, root: 'workbook' },
  docx: { path: 'word/document.xml', type: `${office}wordprocessingml.document.main+xml`, root: 'document' },
  pptx: { path: 'ppt/presentation.xml', type: `${office}presentationml.presentation.main+xml`, root: 'presentation' },
} as const
const text = (value: string) => new TextEncoder().encode(value)
export function fileToEmbed(ending: keyof typeof kinds, words: string, macros = false): Uint8Array {
  const { path, type, root } = kinds[ending],
    file = new OfficePackage(new Map())
  file.relate('', relation, path)
  file.setBytes(path, text(`<${root}><words>${words}</words></${root}>`), type)
  if (macros) file.setBytes('xl/vbaProject.bin', text('Macro'), 'application/vnd.ms-office.vbaProject')
  return file.save()
}
function broken(): Uint8Array {
  const file = OfficePackage.open(fileToEmbed('xlsx', 'Budget 2026'))
  file.setBytes('_rels/.rels', text('<Relationships><Relationship'))
  return file.save()
}
function archive(): Uint8Array {
  const file = new OfficePackage(new Map())
  file.setBytes('notes.txt', text('Notes'), 'text/plain')
  return file.save()
}
export const filesToEmbed: ReadonlyMap<string, Uint8Array> = new Map([
  ['u_workbook', fileToEmbed('xlsx', 'Budget 2026')],
  ['u_second', fileToEmbed('xlsx', 'Budget 2027')],
  ['u_letter', fileToEmbed('docx', 'Dear reader')],
  ['u_show', fileToEmbed('pptx', 'Kickoff')],
  ['u_macros', fileToEmbed('xlsx', 'Budget 2026', true)],
  ['u_archive', archive()],
  ['u_broken', broken()],
  ['u_damaged', fileToEmbed('xlsx', 'Budget 2026').subarray(0, -40)],
  ['u_locked', Uint8Array.of(0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0, 0, 0, 0)],
])
