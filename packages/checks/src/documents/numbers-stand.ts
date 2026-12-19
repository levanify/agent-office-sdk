import { elementsOf, everyElement, textOf, withChildren, type Element } from '@office/ooxml'
import type { OpenDocument } from './sample-document.ts'

interface Field { readonly code: string; readonly said: string; readonly shows: boolean }
const follows = /^\s*(SEQ|REF|NOTEREF)\b/
function fieldsOf(p: Element, seen: (run: Element, code: string) => void = () => undefined): readonly Field[] {
  const open: Field[] = [], done: Field[] = [], now = (next: Field): void => { open.splice(-1, 1, next) }
  for (const run of everyElement(p)) {
    if (run.name !== 'w:r') continue
    for (const e of elementsOf(run)) {
      const last = open.at(-1), kind = e.name === 'w:fldChar' ? e.attributes['w:fldCharType'] : undefined
      if (kind === 'begin') open.push({ code: '', said: '', shows: false })
      else if (last === undefined) continue
      else if (kind === 'separate') now({ ...last, shows: true })
      else if (kind === 'end') done.push(...open.splice(-1))
      else if (e.name === 'w:instrText') now({ ...last, code: last.code + textOf(e) })
      else if (last.shows) { now({ ...last, said: last.said + textOf(e) }); seen(run, last.code) }
    }
  }
  return done
}
export function withoutNumbers(tree: Element): Element {
  const results = new Set<Element>()
  for (const p of everyElement(tree)) if (p.name === 'w:p') fieldsOf(p, (run, code) => { if (follows.test(code)) results.add(run) })
  const walk = (e: Element): Element => withChildren(e, e.children.flatMap((c): readonly (Element | string)[] => (typeof c === 'string' ? [c] : results.has(c) ? [] : [walk(c)])))
  return results.size === 0 ? tree : walk(tree)
}
export function numbersStand({ reader }: OpenDocument): boolean {
  const counts = new Map<string, number>()
  return reader.paragraphs.flatMap((p) => fieldsOf(p)).every(({ code, said }) => {
    const name = /^\s*SEQ\s+(\S+)\s+\\\* ARABIC\s*$/.exec(code)?.[1]
    if (name === undefined) return true
    const next = (counts.get(name) ?? 0) + 1
    counts.set(name, next)
    return said === String(next)
  })
}
