import { child, elementsOf, textOf, withChildren, type Element, type Node } from '@office/ooxml'
import { contentOf, fieldName, wrappers } from '../model/inline.ts'
import { textNode } from '../model/inline-tree.ts'

export interface Item { readonly run: Element | undefined; readonly node: Element }
export interface Bead { readonly kind: 'letter' | 'thing' | 'mark'; readonly key: string; readonly around: readonly Element[]; readonly items: readonly Item[] }
export type NameThing = (node: Element) => string

export const countedAgain: ReadonlySet<string> = new Set(['PAGE', 'NUMPAGES', 'SECTIONPAGES', 'SECTION', 'PAGEREF', 'REF', 'NOTEREF', 'SEQ', 'STYLEREF', 'TOC', 'INDEX', 'TOA', 'BIBLIOGRAPHY', 'DATE', 'TIME', 'SAVEDATE', 'PRINTDATE', 'CREATEDATE', 'FILENAME', 'NUMWORDS', 'NUMCHARS', 'REVNUM', 'LISTNUM', 'AUTONUM'])
export const codeSaid = (code: string): string => { const [first = '', ...rest] = code.trim().split(/\s+/); return [first.toUpperCase(), ...rest.filter((w) => !/^\\\*$|^MERGEFORMAT$/i.test(w)).map((w) => w.replace(/^\\([a-z])$/i, (_all, letter: string) => `\\${letter.toLowerCase()}`)).sort()].join(' ') }
const headings: ReadonlySet<string> = new Set(['w:sdtPr', 'w:sdtEndPr', 'w:smartTagPr', 'w:customXmlPr'])
const letters: ReadonlySet<string> = new Set(['w:t', 'w:delText'])
const runsIn = (parent: Element): readonly Item[] => elementsOf(parent).flatMap((c): readonly Item[] => (c.name === 'w:pPr' || headings.has(c.name) ? [] : c.name === 'w:r' ? elementsOf(c).filter((node) => node.name !== 'w:rPr').map((node) => ({ run: c, node })) : [{ run: undefined, node: c }]))
const fieldMark = ({ node }: Item): string | undefined => (node.name === 'w:fldChar' ? node.attributes['w:fldCharType'] : undefined)
function endOf(items: readonly Item[], from: number): number | undefined {
  let deep = 0
  for (let i = from; i < items.length; i++) { const item = items[i], mark = item === undefined ? undefined : fieldMark(item); if (mark === 'begin') deep++; else if (mark === 'end' && --deep === 0) return i }
  return undefined
}
const said = (e: Element): string => (letters.has(e.name) ? textOf(e) : elementsOf(e).map(said).join(''))
function fieldKey(items: readonly Item[]): string {
  let code = '', result = '', deep = 0, shows = false
  for (const item of items) {
    const mark = fieldMark(item)
    if (mark === 'begin') deep++
    else if (mark === 'end') deep--
    else if (mark === 'separate' && deep === 1) shows = true
    else if (item.node.name === 'w:instrText' && deep === 1 && !shows) code += textOf(item.node)
    else if (shows) result += said(item.node)
  }
  return `field ${codeSaid(code)}${countedAgain.has(fieldName(code)) ? '' : ` ${result}`}`
}

export function beadsOf(p: Element, nameOf: NameThing): readonly Bead[] {
  const out: Bead[] = []
  const walk = (parent: Element, around: readonly Element[]): void => {
    const items = runsIn(parent)
    for (let i = 0; i < items.length; i++) {
      const item = items[i]
      if (item === undefined) continue
      const { run, node } = item, end = fieldMark(item) === 'begin' ? endOf(items, i) : undefined
      if (end !== undefined) { const all = items.slice(i, end + 1); out.push({ kind: 'thing', key: fieldKey(all), around, items: all }); i = end; continue }
      if (run === undefined && node.name === 'w:fldSimple') { const code = node.attributes['w:instr'] ?? ''; out.push({ kind: 'thing', key: `field ${codeSaid(code)}${countedAgain.has(fieldName(code)) ? '' : ` ${said(node)}`}`, around, items: [item] }); continue }
      if (run === undefined && wrappers.has(node.name)) { const before = out.length, inner = [...around, node]; walk(node, inner); if (out.length === before) out.push({ kind: 'mark', key: '', around: inner, items: [] }); continue }
      if (letters.has(node.name)) { for (const letter of textOf(node).split('')) out.push({ kind: 'letter', key: letter, around, items: [item] }); continue }
      const content = run === undefined ? undefined : contentOf(node), isMaths = node.name === 'm:oMath' || node.name === 'm:oMathPara'
      if (isMaths || content?.[0] === 'object' || content?.[0] === 'note') out.push({ kind: 'thing', key: nameOf(node), around, items: [item] })
      else if (content === undefined || content[1] === '') out.push({ kind: 'mark', key: node.name, around, items: [item] })
      else out.push({ kind: 'thing', key: content[1], around, items: [item] })
    }
  }
  walk(p, [])
  return out
}

function runsOf(beads: readonly Bead[]): readonly Node[] {
  const out: Node[] = []
  let run: Element | undefined, nodes: Element[] = [], text = '', name = ''
  const endText = (): void => { if (text !== '') nodes.push(textNode(text, name)); text = '' }
  const endRun = (): void => { endText(); if (run !== undefined) { const look = child(run, 'w:rPr'); out.push(withChildren(run, [...(look === undefined ? [] : [look]), ...nodes])) } run = undefined; nodes = [] }
  for (const { kind, key, items } of beads) for (const item of items) {
    if (item.run !== run) endRun()
    if (item.run === undefined) { out.push(item.node); continue }
    run = item.run
    if (kind !== 'letter') { endText(); nodes.push(item.node); continue }
    if (item.node.name !== name) endText()
    name = item.node.name
    text += key
  }
  endRun()
  return out
}
function gathered(beads: readonly Bead[], deep: number): readonly Node[] {
  const out: Node[] = []
  for (let from = 0; from < beads.length;) {
    const holder = beads[from]?.around[deep]
    let to = from + 1
    while (to < beads.length && beads[to]?.around[deep] === holder) to++
    const these = beads.slice(from, to)
    out.push(...(holder === undefined ? runsOf(these) : [withChildren(holder, [...elementsOf(holder).filter((c) => headings.has(c.name)), ...gathered(these, deep + 1)])]))
    from = to
  }
  return out
}
export const threaded = (settings: Element | undefined, beads: readonly Bead[]): readonly Node[] => [...(settings === undefined ? [] : [settings]), ...gathered(beads, 0)]

export interface Word { readonly key: string; readonly from: number; readonly to: number }
const inWord = /[\p{L}\p{N}_\uD800-\uDFFF]/u
export function wordsAmong(beads: readonly Bead[]): readonly Word[] {
  const out: Word[] = []
  for (let from = 0; from < beads.length;) {
    let to = from + 1, key = beads[from]?.key ?? ''
    if (beads[from]?.kind === 'letter' && inWord.test(key)) while (beads[to]?.kind === 'letter' && inWord.test(beads[to]?.key ?? '')) key += beads[to++]?.key ?? ''
    out.push({ key, from, to })
    from = to
  }
  return out
}
