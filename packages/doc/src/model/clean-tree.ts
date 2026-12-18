import { isNotForAll, mayOpen } from '@office/draw'
import { child, elementsOf, everyElement, withAttributes, withChildren, type Element, type Node } from '@office/ooxml'
import type { DocReader } from './doc.ts'
import { relationTypes } from './parts.ts'
import { evenPages } from './section-changes.ts'
import { codeIsShown, counts, unseenFieldParts, type IsHidden } from './shown-fields.ts'
import { acceptAll, settled } from './tracked.ts'
import { switchOf, wholeOf } from './tree.ts'

const allowed = /^image\/|\.wordprocessingml\.(document\.main|styles|numbering|settings|footnotes|endnotes|header|footer|fontTable)\+xml$|\.drawingml\.(chart|chartshapes|diagram\w+)\+xml$|\.theme(Override)?\+xml$|ms-office\.(chartex|chartstyle|chartcolorstyle|drawingml\.diagramDrawing)\+xml$|ms-word\.document\.macroEnabled\.main\+xml$/
const leftOut: ReadonlySet<string> = new Set(['c:externalData', 'cx:externalData', 'w:dataBinding', 'w15:dataBinding', 'w:altChunk', 'w:subDoc', 'w:permStart', 'w:permEnd', 'w:control', 'w:embedRegular', 'w:embedBold', 'w:embedItalic', 'w:embedBoldItalic', 'w:delText', 'w:delInstrText', 'w:smartTagPr', 'w:customXmlPr', 'w:listItem', 'w:helpText', 'w:statusText', 'w:entryMacro', 'w:exitMacro'])
const leftOutOfFiles: ReadonlySet<string> = new Set(['w:proofErr'])
const keptSettings: ReadonlySet<string> = new Set([
  'w:view', 'w:zoom', 'w:mirrorMargins', 'w:alignBordersAndEdges', 'w:bordersDoNotSurroundHeader', 'w:bordersDoNotSurroundFooter', 'w:gutterAtTop', 'w:stylePaneFormatFilter', 'w:defaultTabStop', 'w:autoHyphenation', 'w:consecutiveHyphenLimit', 'w:hyphenationZone',
  'w:doNotHyphenateCaps', 'w:evenAndOddHeaders', 'w:bookFoldRevPrinting', 'w:bookFoldPrinting', 'w:characterSpacingControl', 'w:noLineBreaksAfter', 'w:noLineBreaksBefore', 'w:footnotePr', 'w:endnotePr', 'w:compat', 'm:mathPr', 'w:themeFontLang', 'w:clrSchemeMapping', 'w:decimalSymbol', 'w:listSeparator', 'w:displayBackgroundShape',
])
export type CleanFor = 'file' | 'screen'
export const typeStays = (type: string | undefined): boolean => allowed.test(type ?? '')
export const opensOutside = (r: { readonly type: string; readonly target: string }): boolean => r.type === relationTypes.hyperlink && mayOpen(r.target)
export const settingStays = (name: string): boolean => keptSettings.has(name)
const isOwnMark = (name: string | undefined): boolean => name?.startsWith('office:') === true

const around: ReadonlySet<string> = new Set(['w:hyperlink', 'w:fldSimple', 'w:sdt', 'm:oMath', 'm:oMathPara'])
const isRun = (e: Element): boolean => e.name === 'w:r' || e.name === 'm:r'
const holdsRuns = (nodes: readonly Node[]): boolean => nodes.some((c) => typeof c !== 'string' && [...everyElement(c)].some(isRun))
const isHiddenRow = (e: Element): boolean => e.name === 'w:tr' && switchOf(child(e, 'w:trPr'), 'w:hidden') === true
function hiddenRuns(doc: DocReader, root: Element): IsHidden {
  const inRows = new Set([...everyElement(root)].filter(isHiddenRow).flatMap((row) => [...everyElement(row)].filter(isRun)))
  return (run, paragraph) => inRows.has(run) || (paragraph !== undefined && doc.formatting.run(run, paragraph).hidden)
}
export function isUnusedEdge(doc: DocReader, e: Element): boolean {
  if (e.name !== 'w:headerReference' && e.name !== 'w:footerReference') return false
  return e.attributes['w:type'] === 'first' ? !doc.sections.some((s) => switchOf(s.properties, 'w:titlePg') === true) : e.attributes['w:type'] === 'even' && !evenPages(doc)
}
function chosenOnly(list: Element): Element {
  const chosen = wholeOf(child(list, 'w:result')?.attributes['w:val']) ?? wholeOf(child(list, 'w:default')?.attributes['w:val']) ?? 0, entries = elementsOf(list).filter((c) => c.name === 'w:listEntry')
  return entries.every((c, i) => i === chosen || c.attributes['w:val'] === '') ? list : withChildren(list, list.children.map((c) => (typeof c === 'string' || c.name !== 'w:listEntry' || c === entries[chosen] ? c : withAttributes(c, { 'w:val': '' }))))
}
export function cleanTree(doc: DocReader, root: Element, known: ReadonlySet<string>, use: CleanFor): Element {
  const hidden = hiddenRuns(doc, root), unseen = unseenFieldParts(root, hidden), file = use === 'file'
  const many = (children: readonly Node[], paragraph: Element | undefined): readonly Node[] => children.flatMap((c): readonly Node[] => (typeof c === 'string' ? [c] : walk(c, paragraph)))
  const own = (e: Element, outer: Element | undefined): readonly Node[] => many(e.name === 'w:sdt' ? child(e, 'w:sdtContent')?.children ?? [] : e.children, outer)
  const walk = (e: Element, outer: Element | undefined): readonly Node[] => {
    if (leftOut.has(e.name) || e.name.startsWith('c15:filtered') || (file && leftOutOfFiles.has(e.name)) || unseen.has(e) || isUnusedEdge(doc, e)) return []
    if (file && e.name === 'w:sdt' && isOwnMark(child(child(e, 'w:sdtPr'), 'w:tag')?.attributes['w:val'])) return own(e, outer)
    if (e.name === 'w:smartTag' || e.name === 'w:customXml') return own(e, outer)
    if (e.name === 'w:hyperlink' && e.attributes['r:id'] !== undefined && !known.has(e.attributes['r:id'])) return many(e.children, outer)
    if (e.name === 'w:fldSimple' && !codeIsShown(e.attributes['w:instr'] ?? '')) return many(e.children, outer)
    if (isRun(e) && hidden(e, outer)) { const marks = e.children.filter((c) => typeof c !== 'string' && (c.name === 'w:fldChar' || c.name === 'w:instrText') && !unseen.has(c)); return marks.length === 0 ? [] : marks.length === e.children.length ? [e] : [withChildren(e, [...e.children.filter((c) => typeof c !== 'string' && c.name === 'w:rPr'), ...many(marks, outer)])] }
    if (e.name === 'w:object') return [{ ...e, name: 'w:pict', attributes: {}, children: many(elementsOf(e).filter((c) => c.name !== 'o:OLEObject'), outer) }]
    if (e.name === 'w:ddList' && chosenOnly(e) !== e) return [chosenOnly(e)]
    if (e.name === 'w:lvl' && switchOf(child(e, 'w:rPr'), 'w:vanish') === true && child(e, 'w:lvlText') !== undefined) return [withChildren(e, e.children.filter((c) => typeof c === 'string' || c.name !== 'w:lvlText'))]
    if (e.name === 'mc:AlternateContent') {
      const choice = child(e, 'mc:Choice'), fallback = child(e, 'mc:Fallback'), isNew = choice === undefined || [...everyElement(e)].some((x) => x.name === 'w14:contentPart' || x.name === 'wpc:wpc')
      if (isNew) return many(fallback?.children ?? [], outer)
      if (elementsOf(e).some((c) => c !== choice)) return walk(withChildren(e, [choice]), outer)
    }
    const bad = Object.keys(e.attributes).filter((name) => (file && name.startsWith('w:rsid')) || (name.startsWith('r:') && e.attributes[name] !== '' && !known.has(e.attributes[name] ?? '')))
    if (bad.some((name) => name.startsWith('r:')) && e.name !== 'a:blip' && e.name !== 'v:imagedata') return []
    const kept = bad.length === 0 ? e : withAttributes(e, Object.fromEntries(bad.map((name) => [name, undefined]))), inner = kept.name === 'w:p' ? e : outer, next = many(kept.children, inner)
    if (around.has(e.name) && !holdsRuns(next) && holdsRuns(e.children) && !counts(e.attributes['w:instr'] ?? '')) return e.name.startsWith('m:') ? [] : own(e, outer)
    if (e.name === 'w:r' && next.length < e.children.length && next.every((c) => typeof c !== 'string' && c.name === 'w:rPr')) return []
    return [next.length === kept.children.length && next.every((c, i) => c === kept.children[i]) ? kept : withChildren(kept, next)]
  }
  const [next] = walk(root, undefined)
  return next === undefined || typeof next === 'string' ? root : next
}
export function nothingToHide(doc: DocReader, e: Element, known: ReadonlySet<string>): boolean {
  if (e.name !== 'w:tbl') return isOpen(doc, e, known)
  const ids = [...known].join(), rows = elementsOf(e).filter((c) => c.name === 'w:tr')
  return isOpen(doc, withChildren(e, e.children.filter((c) => typeof c === 'string' || c.name !== 'w:tr')), known) && rows.every((row) => doc.rowIsOpen(row, ids, () => isOpen(doc, row, known)))
}
function isOpen(doc: DocReader, e: Element, known: ReadonlySet<string>): boolean {
  const [accepted] = settled(e, acceptAll)
  return accepted === e && ![...everyElement(e)].some(isNotForAll) && !leftOut.has(e.name) && cleanTree(doc, e, known, 'screen') === e
}
