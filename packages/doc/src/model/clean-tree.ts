import { isHiddenObject } from '@office/draw'
import { child, elementsOf, everyElement, withAttributes, withChildren, type Element, type Node } from '@office/ooxml'
import type { DocReader } from './doc.ts'
import { relationTypes } from './parts.ts'
import { acceptAll, settled } from './tracked.ts'
import { switchOf } from './tree.ts'

const allowed = /^image\/|\.wordprocessingml\.(document\.main|styles|numbering|settings|footnotes|endnotes|header|footer|fontTable)\+xml$|\.drawingml\.(chart|chartshapes|diagram\w+)\+xml$|\.theme(Override)?\+xml$|ms-office\.(chartex|chartstyle|chartcolorstyle|drawingml\.diagramDrawing)\+xml$|ms-word\.document\.macroEnabled\.main\+xml$/
const leftOut: ReadonlySet<string> = new Set(['c:externalData', 'cx:externalData', 'w:dataBinding', 'w15:dataBinding', 'w:altChunk', 'w:subDoc', 'w:permStart', 'w:permEnd', 'w:control', 'w:embedRegular', 'w:embedBold', 'w:embedItalic', 'w:embedBoldItalic'])
const leftOutOfFiles: ReadonlySet<string> = new Set(['w:smartTagPr', 'w:customXmlPr', 'w:proofErr'])
const keptSettings: ReadonlySet<string> = new Set([
  'w:view', 'w:zoom', 'w:mirrorMargins', 'w:alignBordersAndEdges', 'w:bordersDoNotSurroundHeader', 'w:bordersDoNotSurroundFooter', 'w:gutterAtTop', 'w:stylePaneFormatFilter', 'w:defaultTabStop', 'w:autoHyphenation', 'w:consecutiveHyphenLimit', 'w:hyphenationZone',
  'w:doNotHyphenateCaps', 'w:evenAndOddHeaders', 'w:bookFoldRevPrinting', 'w:bookFoldPrinting', 'w:characterSpacingControl', 'w:noLineBreaksAfter', 'w:noLineBreaksBefore', 'w:footnotePr', 'w:endnotePr', 'w:compat', 'm:mathPr', 'w:themeFontLang', 'w:clrSchemeMapping', 'w:decimalSymbol', 'w:listSeparator', 'w:displayBackgroundShape',
])
const openTo = /^(https?|mailto):/i
export type CleanFor = 'file' | 'screen'
export const typeStays = (type: string | undefined): boolean => allowed.test(type ?? '')
export const opensOutside = (r: { readonly type: string; readonly target: string }): boolean => r.type === relationTypes.hyperlink && openTo.test(r.target)
export const settingStays = (name: string): boolean => keptSettings.has(name)
const isOwnMark = (name: string | undefined): boolean => name?.startsWith('office:') === true

type Hidden = (run: Element, paragraph: Element) => boolean
const hiddenRuns = (doc: DocReader): Hidden => (run, paragraph) => {
  const own = child(run, 'w:rPr')
  return switchOf(own, 'w:specVanish') !== true && doc.formatting.run(run, paragraph).hidden && elementsOf(run).every((c) => c.name !== 'w:fldChar' && c.name !== 'w:instrText')
}
export function cleanTree(doc: DocReader, root: Element, known: ReadonlySet<string>, use: CleanFor): Element {
  const hidden = hiddenRuns(doc), file = use === 'file'
  const many = (children: readonly Node[], paragraph: Element | undefined): readonly Node[] => children.flatMap((c): readonly Node[] => (typeof c === 'string' ? [c] : walk(c, paragraph)))
  const walk = (e: Element, outer: Element | undefined): readonly Node[] => {
    if (leftOut.has(e.name) || (file && leftOutOfFiles.has(e.name))) return []
    if (file && e.name === 'w:sdt' && isOwnMark(child(child(e, 'w:sdtPr'), 'w:tag')?.attributes['w:val'])) return many(child(e, 'w:sdtContent')?.children ?? [], outer)
    if (e.name === 'w:hyperlink' && e.attributes['r:id'] !== undefined && !known.has(e.attributes['r:id'])) return many(e.children, outer)
    if (e.name === 'w:r' && outer !== undefined && hidden(e, outer)) return []
    if (e.name === 'w:object') return [{ ...e, name: 'w:pict', attributes: {}, children: many(elementsOf(e).filter((c) => c.name !== 'o:OLEObject'), outer) }]
    if (e.name === 'mc:AlternateContent' && elementsOf(e).some((c) => [...everyElement(c)].some((x) => x.name === 'w14:contentPart' || x.name === 'wpc:wpc'))) return many(child(e, 'mc:Fallback')?.children ?? [], outer)
    const bad = Object.keys(e.attributes).filter((name) => (file && name.startsWith('w:rsid')) || (name.startsWith('r:') && e.attributes[name] !== '' && !known.has(e.attributes[name] ?? '')))
    if (bad.some((name) => name.startsWith('r:')) && e.name !== 'a:blip' && e.name !== 'v:imagedata') return []
    const own = bad.length === 0 ? e : withAttributes(e, Object.fromEntries(bad.map((name) => [name, undefined]))), inner = own.name === 'w:p' ? e : outer, next = many(own.children, inner)
    return [next.length === own.children.length && next.every((c, i) => c === own.children[i]) ? own : withChildren(own, next)]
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
  return accepted === e && ![...everyElement(e)].some(isHiddenObject) && !leftOut.has(e.name) && cleanTree(doc, e, known, 'screen') === e
}
