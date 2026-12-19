import { readDocument } from '../../doc/src/file/read-document.ts'

// Compares two Word files by what a reader sees: the text of every paragraph with the look of each letter, and the pictures, symbols, notes, fields and objects between them. The page numbers of a table of contents are worked out again with every edit, so they do not count. kept.mjs uses it.
const inside = function* (part) { for (const child of part.children) if (typeof child !== 'string') { yield child; if (child.name !== 'mc:Fallback') yield* inside(child) } }
const wordsOf = (part) => part.children.map((child) => (typeof child === 'string' ? child : '')).join(''), unseen = new Set(['w:rPr', 'w:lastRenderedPageBreak', 'w:t', 'w:instrText', 'w:delText'])
function seen(doc, paragraph) {
  const pieces = []
  for (const run of inside(paragraph)) if (run.name === 'w:r') {
    const look = JSON.stringify(doc.formatting.run(run, paragraph)), text = run.children.filter((child) => child.name === 'w:t').map(wordsOf).join(''), others = run.children.filter((child) => typeof child !== 'string' && !unseen.has(child.name)).map((child) => child.name), last = pieces.at(-1)
    if (text !== '') { if (last?.look === look) last.text += text; else pieces.push({ look, text }) }
    for (const name of others) pieces.push({ look: name, text: '' })
  }
  const leadsToPages = [...inside(paragraph)].some((part) => part.name === 'w:instrText' && wordsOf(part).includes('PAGEREF')), page = leadsToPages ? pieces.findLast((piece) => piece.text !== '') : undefined
  if (page !== undefined) page.text = 'a page'
  return JSON.stringify([doc.formatting.paragraph(paragraph), pieces])
}
export function documentOf(bytes) {
  const { doc } = readDocument(bytes, 'Compared')
  return doc.stories.flatMap(({ path }) => [...inside(doc.tree(path))].filter((part) => part.name === 'w:p').map((paragraph) => seen(doc, paragraph)))
}
export function paragraphsLost(was, now) {
  const left = new Map()
  for (const one of now) left.set(one, (left.get(one) ?? 0) + 1)
  return was.filter((one) => { const n = left.get(one) ?? 0; left.set(one, n - 1); return n < 1 })
}
export const isEmpty = (one) => one.endsWith(',[]]')
