import { wordPolicy } from '../model/hyphenation.ts'
import { noteMarks } from '../model/footnote-numbers.ts'
import { child, childrenOf, elementsOf, type Element } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { evenPages } from '../model/section-changes.ts'
import { lengthOf, switchOf, valueOf, wholeOf } from '../model/tree.ts'
import type { LayoutRules } from './layout-work.ts'

const narrowestSpace = 0.75
export function rulesOf(doc: DocReader, known: WeakMap<Element, LayoutRules>): LayoutRules {
  const settings = doc.tree(doc.related('settings') ?? ''),
    found = settings === undefined ? undefined : known.get(settings)
  if (found !== undefined) return found
  const made = readRules(doc, settings)
  if (settings !== undefined) known.set(settings, made)
  return made
}
function readRules(doc: DocReader, settings: Element | undefined): LayoutRules {
  const compat = child(settings, 'w:compat'),
    version = childrenOf(compat, 'w:compatSetting').find((e) => e.attributes['w:name'] === 'compatibilityMode')
      ?.attributes['w:val']
  const mode = wholeOf(version) ?? 12
  return {
    hyphenation: wordPolicy(settings),
    version: mode,
    justify: {
      alsoBeforeBreaks: switchOf(compat, 'w:doNotExpandShiftReturn') !== true,
      narrowestSpace: mode >= 15 ? narrowestSpace : 1,
    },
    gapsAdd: switchOf(compat, 'w:doNotUseHTMLParagraphAutoSpacing') === true,
    gridInTables: switchOf(compat, 'w:adjustLineHeightInTable') === true,
    tabEvery: lengthOf(valueOf(settings, 'w:defaultTabStop')) ?? 36,
    even: evenPages(doc),
  }
}
export interface Notes {
  readonly numbers: ReadonlyMap<string, string>
  readonly elements: ReadonlyMap<string, Element>
  readonly separator: Element | undefined
  readonly continuation: Element | undefined
  readonly ends: ReadonlyMap<number, readonly string[]>
  readonly paths: Readonly<Record<'f' | 'e', string>>
}
export function notesOf(doc: DocReader): Notes {
  const numbers = new Map<string, string>(),
    elements = new Map<string, Element>(),
    ends = new Map<number, string[]>(),
    paths = { f: doc.related('footnotes') ?? '', e: doc.related('endnotes') ?? '' }
  for (const kind of ['f', 'e'] as const) {
    const tree = doc.tree(paths[kind])
    for (const e of tree === undefined ? [] : elementsOf(tree)) elements.set(`${kind}${e.attributes['w:id'] ?? ''}`, e)
  }
  for (const [id, entry] of noteMarks(doc)) numbers.set('f' + id, entry.label)
  for (const [id, entry] of noteMarks(doc, 'endnote')) {
    const target =
      entry.placement === 'section'
        ? (doc.sections.find(
            (section) => section.number >= entry.section && switchOf(section.properties, 'w:noEndnote') !== true,
          )?.number ?? doc.sections.length)
        : doc.sections.length
    const keys = ends.get(target) ?? []
    keys.push('e' + id)
    ends.set(target, keys)
    numbers.set('e' + id, entry.label)
  }
  const ruleOf = (type: string): Element | undefined =>
    [...elements].find(([key, e]) => key.startsWith('f') && e.attributes['w:type'] === type)?.[1]
  return {
    numbers,
    elements,
    ends,
    paths,
    separator: ruleOf('separator'),
    continuation: ruleOf('continuationSeparator'),
  }
}

export function gridOf(properties: Element): { readonly grid?: number } {
  const e = child(properties, 'w:docGrid'),
    type = e?.attributes['w:type'],
    pitch = lengthOf(e?.attributes['w:linePitch'])
  return pitch !== undefined && pitch > 0 && (type === 'lines' || type === 'linesAndChars' || type === 'snapToChars')
    ? { grid: pitch }
    : {}
}
