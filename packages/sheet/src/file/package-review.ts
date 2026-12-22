import { OfficePackage, type Relation } from '@office/ooxml'
import type { WorkbookReader } from '../model/workbook.ts'
import { sameBytes } from './changed-package.ts'
import { OpenedFile } from './opened-file.ts'
import { originalFile } from './read-workbook.ts'
import { isSigned } from './unknown-parts.ts'

function internal(file: OpenedFile, path: string): readonly Relation[] {
  return file.parts.relations(path).filter((r) => !r.external)
}
function sameBinding(file: OpenedFile, path: string, r: Relation): boolean {
  return internal(file, path).some(
    (candidate) => candidate.id === r.id && candidate.type === r.type && candidate.target === r.target,
  )
}
function samePart(before: OpenedFile, after: OpenedFile, path: string): boolean {
  return (
    before.parts.contentType(path) === after.parts.contentType(path) &&
    sameBytes(before.parts.bytes(path), after.parts.bytes(path))
  )
}
function projectTree(source: OpenedFile, root: string): ReadonlySet<string> {
  const queue = [root]
  const paths = new Set<string>()
  for (let name = queue.pop(); name !== undefined; name = queue.pop()) {
    if (paths.has(name) || name === source.workbook) continue
    paths.add(name)
    for (const item of internal(source, name)) queue.push(item.target)
  }
  return paths
}
function projectReview(
  before: OpenedFile,
  after: OpenedFile,
  link: Relation,
  paths: ReadonlySet<string>,
  label: string,
  clean: boolean,
) {
  if (clean && ![...paths].some((path) => after.parts.has(path)) && !sameBinding(after, after.workbook, link))
    return label + ' was omitted from this copy.'
  if (!sameBinding(after, after.workbook, link)) return label + ' is missing its original workbook link.'
  for (const path of paths) {
    if (!after.parts.has(path)) return label + ' is missing a part.'
    if (!samePart(before, after, path) || internal(before, path).some((r) => !sameBinding(after, path, r)))
      return label + ' or a linked part changed.'
  }
  return label + ' and its linked parts were preserved byte for byte. No macros were run.'
}
export function packageReview(
  book: WorkbookReader,
  base: OpenedFile,
  bytes: Uint8Array,
  clean: boolean,
): readonly string[] {
  const saved = book.keptPart(originalFile)
  if (saved === undefined) return []
  if (clean && book.keptPaths.length === 1 && book.unknownParts.length === 0) return []
  const before = clean ? new OpenedFile(OfficePackage.open(saved)) : base
  const projects = before.related(before.workbook, 'vbaProject').filter((r) => !r.external)
  const signed = isSigned(before)
  const unknown = book.unknownParts.filter((path) => before.parts.has(path))
  if (!signed && projects.length === 0 && unknown.length === 0) return []
  const after = bytes === saved ? before : new OpenedFile(OfficePackage.open(bytes))
  const notes: string[] = []
  const seen = new Set<string>()
  if (signed && !isSigned(after)) notes.push('This copy no longer has the original workbook signature.')
  for (const [index, project] of projects.entries()) {
    const paths = projectTree(before, project.target)
    for (const path of paths) seen.add(path)
    notes.push(projectReview(before, after, project, paths, 'VBA project ' + (index + 1), clean))
  }
  let number = 0
  for (const path of unknown) {
    if (seen.has(path)) continue
    seen.add(path)
    const label = 'Unrecognized workbook part ' + ++number
    if (!after.parts.has(path)) notes.push(label + (clean ? ' was omitted from this copy.' : ' is missing.'))
    else if (!samePart(before, after, path)) notes.push(label + ' changed.')
  }
  return notes.length <= 8 ? notes : [...notes.slice(0, 7), notes.length - 7 + ' more workbook findings.']
}
