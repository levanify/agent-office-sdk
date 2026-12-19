import { elementsOf, type Element } from '@office/ooxml'

const oldObject = /^v:(?:shape|rect|oval|line|group|roundrect|image|polyline|arc|curve)$/
const isSaidHidden = (e: Element): boolean => e.attributes['hidden'] === '1' || e.attributes['hidden'] === 'true' || /visibility:\s*hidden/.test(e.attributes['style'] ?? '')
export function isHiddenObject(e: Element): boolean {
  if (oldObject.test(e.name)) return isSaidHidden(e)
  if (e.name === 'w:drawing') return elementsOf(e).some((c) => isSaidHidden(c) || elementsOf(c).some((d) => d.name === 'wp:docPr' && isSaidHidden(d)))
  if (e.name === 'w:pict') { const drawn = elementsOf(e).filter((c) => oldObject.test(c.name)); return drawn.length > 0 && drawn.every(isSaidHidden) }
  return elementsOf(e).some((c) => c.name.endsWith(':cNvPr') && isSaidHidden(c) || /:nv\w+Pr$/.test(c.name) && elementsOf(c).some((d) => d.name.endsWith(':cNvPr') && isSaidHidden(d)))
}
