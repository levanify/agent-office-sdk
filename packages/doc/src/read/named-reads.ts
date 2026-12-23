import { isRefusal, refuse, type Refusal, type Role } from '@office/core'
import { proofLanguages } from '@office/draw'
import { describe } from '../model/address.ts'
import type { DocReader } from '../model/doc.ts'
import { sectionAt } from '../model/section-changes.ts'
import { found } from '../model/targets.ts'
import type { TextEntry } from './content.ts'
import { changes } from './for-role.ts'
import { partOf, reachOf } from './reach.ts'
import { sectionFacts, type SectionFacts } from './section-facts.ts'
import { statistics, type Boundaries, type Statistics } from './statistics.ts'
import { suggestionsIn } from './word-suggestions.ts'

export interface NamedAnswer extends TextEntry {
  readonly documentSection?: SectionFacts
  readonly wordCount?: Statistics
}
type Answers = Iterable<NamedAnswer> | Refusal
interface Asking {
  readonly doc: DocReader
  readonly of: string
  readonly role: Role
  readonly boundaries: Boundaries | undefined
}

function pageSetup({ doc, of }: Asking): Answers {
  const section = sectionAt(doc, of)
  if (isRefusal(section)) return section
  const { id, number } = section
  return [{ id, place: `section ${number}`, kind: 'section', text: '', documentSection: sectionFacts(doc, section) }]
}
function count({ doc, of: asked, boundaries }: Asking): Answers {
  if (boundaries === undefined) return refuse('unsupported', 'This host cannot tell words apart')
  const notes = /^document with notes$/i.test(asked.trim()),
    at = notes ? undefined : partOf(doc, asked),
    query =
      at === undefined ? ({ scope: 'document', includeNotes: notes } as const) : ({ scope: 'place', at } as const),
    wordCount = statistics(doc, { query, boundaries }),
    there = at === undefined ? undefined : found(doc, at)
  if (isRefusal(wordCount)) return wordCount
  if (isRefusal(there)) return there
  return [
    {
      id: there?.id ?? doc.body.id,
      place: there === undefined ? 'Document' : describe(doc, there.id, there.element),
      kind: 'word count',
      text: '',
      wordCount,
    },
  ]
}
function* corrections(doc: DocReader, blocks: Parameters<typeof suggestionsIn>[1], language: 'en-US' | 'en-GB') {
  for (const { at, block, ...fix } of suggestionsIn(doc, blocks, language)) {
    const element = doc.find(block)
    yield {
      id: at,
      place: element === undefined ? block : describe(doc, block, element),
      kind: 'proofing',
      text: JSON.stringify(fix),
    }
  }
}
function proofing({ doc, of: asked, role }: Asking): Answers {
  if (!changes(role)) return refuse('not_allowed', 'Only editors can request corrections')
  const [, said, of] = /^(\S+) of (.+)$/.exec(asked) ?? [],
    language = proofLanguages.find((one) => one === said)
  if (language === undefined || of === undefined)
    return refuse('invalid', 'Name en-US or en-GB and a place, such as "Proofing en-US of Document"')
  const at = partOf(doc, of),
    reach = at === undefined ? undefined : reachOf(doc, at)
  if (isRefusal(reach)) return reach
  const elements =
    reach === undefined
      ? doc.blocks.map((b) => b.element)
      : reach.kind === 'blocks'
        ? reach.blocks.map((b) => b.element)
        : [reach.element]
  if (reach !== undefined && doc.storyOf(reach.id)?.path !== doc.main)
    return refuse('invalid', 'Only the text of the document can be proofread')
  return corrections(
    doc,
    elements.flatMap((e) => doc.paragraphsOf(e)),
    language,
  )
}
const names = [
  { begins: 'Page setup of ', answer: pageSetup },
  { begins: 'Word count of ', answer: count },
  { begins: 'Proofing ', answer: proofing },
] as const
export function namedRead(asking: Omit<Asking, 'of'> & { readonly place: string }): Answers | undefined {
  const { doc, place } = asking,
    named = names.find(({ begins }) => place.startsWith(begins))
  if (named === undefined || !isRefusal(found(doc, place))) return undefined
  return named.answer({ ...asking, of: place.slice(named.begins.length) })
}
