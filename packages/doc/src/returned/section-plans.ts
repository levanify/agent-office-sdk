import type { DocReader } from '../model/doc.ts'
import type { Section } from '../model/flow.ts'
import { pageShape } from '../model/measures.ts'
import { edgeKinds, edgePath, evenPages, hasEdge, sectionStep, withEdge, type EdgeKind, type EdgePages } from '../model/section-changes.ts'
import { setting, switchOf } from '../model/tree.ts'
import { Carried } from './carried.ts'
import type { Comparison, Planned } from './comparison.ts'
import { notThere } from './own-blocks.ts'
import { lineOf } from './matched-blocks.ts'
import { propertyChanges, withChanges } from './properties.ts'

const pagesOf: readonly EdgePages[] = ['default', 'first', 'even']
interface Edge { readonly kind: EdgeKind; readonly pages: EdgePages }
const edges: () => readonly Edge[] = () => edgeKinds.flatMap((kind) => pagesOf.map((pages) => ({ kind, pages })))
const shows = (doc: DocReader, section: Section, { pages }: Edge): boolean => pages === 'default' || (pages === 'first' ? switchOf(section.properties, 'w:titlePg') === true : evenPages(doc))
const shownPath = (doc: DocReader, section: Section, edge: Edge): string | undefined => (shows(doc, section, edge) ? edgePath(doc, section, edge.kind, edge.pages) : undefined)
export interface SectionPair { readonly gave: Section; readonly came: Section }
export interface EdgeChange extends Edge { readonly pair: SectionPair; readonly to: string | undefined }
export interface Edges { readonly paths: ReadonlyMap<string, string>; readonly changes: readonly EdgeChange[] }

export function sectionPairs(gave: DocReader, came: DocReader, cameOf: ReadonlyMap<string, string>): readonly SectionPair[] {
  const theirs = new Map(came.sections.map((s) => [String(s.id), s])), last = gave.sections.at(-1), lastNow = came.sections.at(-1)
  const inside = gave.sections.slice(0, -1).flatMap((s): readonly SectionPair[] => { const other = theirs.get(cameOf.get(s.id) ?? ''); return other === undefined || other === lastNow ? [] : [{ gave: s, came: other }] })
  return last === undefined || lastNow === undefined ? inside : [...inside, { gave: last, came: lastNow }]
}
const textIn = (doc: DocReader, path: string): string => (doc.story(path)?.blocks ?? []).map((b) => lineOf(doc, path, b).print).join('\n')
export function edgesOf(gave: DocReader, came: DocReader, pairs: readonly SectionPair[]): Edges {
  const paths = new Map<string, string>(), taken = new Set<string>(), changes: EdgeChange[] = []
  for (const pair of pairs) for (const edge of edges()) {
    const before = shownPath(gave, pair.gave, edge), after = shownPath(came, pair.came, edge)
    if (before === undefined && after === undefined || (after !== undefined && before !== undefined && paths.get(after) === before)) continue
    if (after !== undefined && before !== undefined && !paths.has(after) && !taken.has(before)) { paths.set(after, before); taken.add(before); continue }
    if (after !== undefined && before !== undefined && textIn(came, after) === textIn(gave, before)) { if (!paths.has(after)) paths.set(after, before); continue }
    if (after === undefined && hasSame(pair, edge)) continue
    if (after !== undefined && before === undefined && textIn(came, after).trim() === '') continue
    changes.push({ ...edge, pair, to: after })
  }
  return { paths, changes }
}
const hasSame = ({ gave, came }: SectionPair, { kind, pages }: Edge): boolean => pages === 'first' && hasEdge(gave.properties, kind, pages) && hasEdge(came.properties, kind, pages)

const samePaper = (a: Section, b: Section): boolean => { const before = pageShape(a.properties), after = pageShape(b.properties); return Math.abs(before.width - after.width) < 0.6 && Math.abs(before.height - after.height) < 0.6 }
const sameColumns = (a: Section, b: Section): boolean => { const before = pageShape(a.properties), after = pageShape(b.properties); return before.line === after.line && before.columns.length === after.columns.length && (before.columns.length === 1 || before.columns.every((c, i) => { const other = after.columns[i]; return other !== undefined && Math.abs(c.width - other.width) < 1 && Math.abs(c.after - other.after) < 1 })) }
function sameMargins({ gave, came }: Comparison, a: Section, b: Section): boolean {
  const before = pageShape(a.properties), after = pageShape(b.properties), shown = (kind: EdgeKind): boolean => pagesOf.some((pages) => shownPath(gave, a, { kind, pages }) !== undefined || shownPath(came, b, { kind, pages }) !== undefined)
  return (['top', 'bottom', 'left', 'right'] as const).every((side) => Math.abs(before[side] - after[side]) < 0.5) && edgeKinds.every((kind) => !shown(kind) || Math.abs(before[kind] - after[kind]) < 0.5)
}
export function sectionPlans(cmp: Comparison, pairs: readonly SectionPair[], { changes }: Edges): readonly Planned[] {
  const main = { gave: cmp.gave.main, came: cmp.came.main }
  const settings = pairs.flatMap(({ gave, came }): readonly Planned[] => {
    const all = propertyChanges(gave.properties, came.properties, (name) => (name === 'w:pgMar' ? sameMargins(cmp, gave, came) : name === 'w:pgSz' ? samePaper(gave, came) : name === 'w:cols' ? sameColumns(gave, came) : undefined), () => undefined), mine = mineSection(cmp, gave)
    if (all.length === 0) return []
    return [{ about: mine?.id ?? main.gave, run: (making, now) => { const section = now.sections.find((s) => s.id === mine?.id); return section === undefined ? notThere : { steps: sectionStep(now, making, section, (s) => withChanges(s, all, new Carried(cmp, making, main.came).element)), asks: [] } } }]
  })
  const made = changes.map(({ kind, pages, pair, to }): Planned => {
    const mine = mineSection(cmp, pair.gave)
    return { about: mine?.id ?? main.gave, run: (making, now) => {
      const section = now.sections.find((s) => s.id === mine?.id), relation = to === undefined ? undefined : new Carried(cmp, making, main.came).edge(kind, to)
      return section === undefined || (to !== undefined && relation === undefined) ? notThere : { steps: sectionStep(now, making, section, (s) => withEdge(s, kind, pages, relation)), asks: [] }
    } }
  })
  const even = evenPages(cmp.came), turned: readonly Planned[] = evenPages(cmp.gave) === even ? [] : [{ about: main.gave, run: (making) => { making.slot('settings', setting('w:evenAndOddHeaders', even)); return { steps: [], asks: [] } } }]
  return [...turned, ...settings, ...made]
}
function mineSection(cmp: Comparison, section: Section): Section | undefined {
  if (section === cmp.gave.sections.at(-1)) return cmp.mine.sections.at(-1)
  const id = cmp.mineOf.get(section.id)
  return cmp.mine.sections.find((s) => s.id === id)
}
