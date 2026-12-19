import { NotAnOfficeFile, OfficePackage } from '../package/office-package.ts'
import { checkPackage } from './check-package.ts'
import { found, type Fault } from './fault.ts'

export function faultsOfFile(bytes: Uint8Array): readonly Fault[] {
  try { return checkPackage(OfficePackage.open(bytes)) } catch (problem) {
    if (problem instanceof NotAnOfficeFile) return [{ part: '', ...found('missing part', 'package', problem.message) }]
    throw problem
  }
}
const ours = /^(?:\[Content_Types\]\.xml|(?:(?:xl|word|ppt|docProps|customXml|_rels|_xmlsignatures|theme|media|worksheets|chartsheets|drawings|charts|tables|slides|slideLayouts|slideMasters|notesSlides|notesMasters|embeddings|comments|threadedComments|persons|externalLinks|pivotTables|pivotCache|diagrams|printerSettings|ctrlProps|activeX|queryTables|richData)\/)*_?[A-Za-z]{0,28}\d*(?:\.(?:xml|vml|bin|rels|sigs|png|jpe?g|emf|wmf))*)$/
const named = (part: string): string => (part === '' ? 'the package' : ours.test(part) ? part : 'a part with a name of its own')
export function faultsInWords(faults: readonly Fault[], most = 20): string {
  const counted = new Map<string, number>()
  for (const { kind, part } of faults) { const its = `"${kind}" in ${named(part)}`; counted.set(its, (counted.get(its) ?? 0) + 1) }
  const all = [...counted].map(([its, n]) => `${n} x ${its}`)
  return `${all.slice(0, most).join(', ')}${all.length > most ? `, and ${all.length - most} more kinds` : ''}`
}
