import type { Recorded } from '@office/core'
import { BlockId, type DocReader } from '@office/doc'
import { elementsOf, everyElement, withChildren, writeXml, type Element } from '@office/ooxml'

interface Stands { readonly above: readonly string[]; readonly beside: string; readonly own: string }
const idIn = (e: Element): string | undefined => { const id = BlockId.safeParse(e.attributes['k']); return id.success ? id.data : undefined }
const fieldEnds: ReadonlySet<string> = new Set(['begin', 'separate', 'end'])
function withoutResults(p: Element): Element {
  let waiting = 0, inside = 0
  const keep = (e: Element): readonly Element[] => {
    const kind = e.name === 'w:fldChar' ? e.attributes['w:fldCharType'] ?? '' : ''
    if (fieldEnds.has(kind)) { if (kind === 'begin') waiting++; else if (kind === 'separate') inside++; else { waiting--; inside = Math.min(inside, waiting) } return [e] }
    if (e.name === 'w:fldSimple') return [withChildren(e, [])]
    if (e.name === 'w:t' && inside > 0) return []
    return [e.name === 'w:t' ? e : withChildren(e, e.children.flatMap((c): readonly (Element | string)[] => (typeof c === 'string' ? [c] : keep(c))))]
  }
  return keep(p)[0] ?? p
}
const shallow = (e: Element): Element => withChildren(e, e.children.flatMap((c): readonly (Element | string)[] => (typeof c === 'string' ? [c] : idIn(c) !== undefined ? [] : [shallow(c)])))
function standing(doc: DocReader): ReadonlyMap<string, Stands> {
  const out = new Map<string, Stands>()
  const walk = (e: Element, above: readonly string[], left: string): void => {
    const id = idIn(e), here = id === undefined ? above : [...above, id]
    if (id !== undefined) out.set(id, { above, beside: left, own: writeXml(shallow(withoutResults(e)), false) })
    let last = ''
    for (const c of elementsOf(e)) { walk(c, here, last); last = idIn(c) ?? last }
  }
  for (const s of doc.stories) if (s.container.name !== 'w:footnotes' && s.container.name !== 'w:endnotes') walk(s.container, [], ''); else for (const note of s.blocks) if (note.attributes['w:type'] === undefined) walk(note, [], '')
  return out
}
const shownStories = (doc: DocReader): ReadonlySet<string> => new Set([
  ...doc.footnotes, ...doc.sections.flatMap((s) => elementsOf(s.properties)).flatMap((e) => doc.story(doc.relation(doc.main, e.attributes['r:id'])?.target ?? '')?.id ?? []),
])
const stylesOf = (doc: DocReader): ReadonlyMap<string, string> => new Map(elementsOf(doc.tree(doc.related('styles') ?? '') ?? { name: 'x', attributes: {}, children: [] }).flatMap((e) => { const id = e.attributes['w:styleId']; return id === undefined ? [] : [[`style/${id}`, writeXml(e, false)] as const] }))
const bookmarksIn = (doc: DocReader): ReadonlySet<string> => new Set(doc.stories.flatMap((s) => [...everyElement(s.container)]).flatMap((e) => (e.name === 'w:bookmarkStart' ? [`bookmark/${e.attributes['w:name'] ?? ''}`] : [])))

const whole: ReadonlySet<string> = new Set(['made', 'style', 'bookmark', 'part'])
function keysOf(place: string, was: ReadonlyMap<string, Stands>): readonly string[] {
  const at = place.split('/'), [first = ''] = at, last = at.at(-1)?.split(':')[0] ?? ''
  return whole.has(first) ? [place] : [last, ...at.filter((id) => id.startsWith('k_') && !was.has(id)).map((id) => `made/${id}`)]
}

export function leftUnsaid(before: DocReader, after: DocReader, { touched }: Recorded): readonly string[] {
  const writes = new Map<string, Set<string>>(), was = standing(before), now = standing(after), out: string[] = []
  for (const t of touched) if ('writes' in t) { for (const key of keysOf(t.writes, was)) writes.set(key, (writes.get(key) ?? new Set()).add(t.what)) }
  const wrote = (ids: readonly string[], ...how: readonly string[]): boolean => ids.some((id) => how.some((h) => writes.get(id)?.has(h)))
  for (const [id, { above, own }] of was) {
    const next = now.get(id), line = [...above, id]
    if (next === undefined) { if (!wrote(line, 'existence') && !wrote(above, 'content')) out.push(`${id} went away`) }
    else if (next.above.at(-1) !== above.at(-1)) { if (!wrote(line, 'existence', 'format') && !wrote(above, 'content') && !wrote(next.above, 'content')) out.push(`${id} stands in another holder`) }
    else if (next.own !== own && !wrote(line, 'content', 'format', 'existence')) out.push(`${id} was changed`)
  }
  for (const [id, { above }] of now) if (!was.has(id) && !wrote([...above, id].map((x) => `made/${x}`), 'existence') && !wrote(above, 'content')) out.push(`${id} came`)
  const shown = shownStories(after)
  for (const id of shownStories(before)) if (!shown.has(id) && !wrote([id, ...(was.get(id)?.above ?? [])], 'existence')) out.push(`${id} is not used any more`)
  const styles = stylesOf(after)
  for (const [key, xml] of stylesOf(before)) if (styles.get(key) !== xml && !wrote([key], 'content', 'existence')) out.push(`${key} was changed`)
  const marks = bookmarksIn(after), had = bookmarksIn(before)
  for (const key of had) if (!marks.has(key) && !wrote([key], 'existence')) out.push(`${key} went away`)
  for (const key of marks) if (!had.has(key) && !wrote([key], 'existence')) out.push(`${key} came`)
  return out
}
