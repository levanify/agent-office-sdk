import { Schema } from 'effect'
import { taking, defineEdit, isRefusal, refuse, UserText, type Context, type Refusal } from '@office/core'
import type { DeckChange } from '../../model/changes.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { guid } from '../../model/sections.ts'
import type { Section, SlideEntry } from '../../model/slides.ts'
import { At, Where, slidesAt, slideAt, changes } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

const input = taking({
  slides: Schema.Array(At).check(Schema.isMinLength(1), Schema.isMaxLength(1000)),
  name: Schema.optional(Schema.Trim.check(Schema.isMinLength(1), Schema.isMaxLength(200))),
  collapsed: Schema.optional(Schema.Boolean),
  where: Schema.optional(Where),
})

type Assignment = Extract<DeckChange, { readonly kind: 'setSections' }>
function create(
  deck: DeckReader,
  group: readonly SlideEntry[],
  owner: Section | undefined,
  section: Section,
  context: Context,
): Assignment {
  const all = deck.slides.filter((slide) => slide.section === owner?.id)
  const start = all.findIndex((slide) => slide.id === group[0]?.id)
  const before = all.slice(0, start),
    after = all.slice(start + group.length)
  const sections: Section[] = []
  const slides: { readonly slide: SlideEntry['id']; readonly section: UserText }[] = []
  const add = (members: readonly SlideEntry[], label: Section) => {
    if (members.length === 0) return
    sections.push(label)
    for (const member of members) if (member.section !== label.id) slides.push({ slide: member.id, section: label.id })
  }
  const sibling = (): Section => ({
    ...owner,
    id: Schema.decodeUnknownSync(UserText)(guid(context)),
    name: owner?.name ?? Schema.decodeUnknownSync(UserText)('Default Section'),
  })
  if (before.length > 0) add(before, owner ?? sibling())
  add(group, section)
  if (after.length > 0) add(after, before.length === 0 && owner ? owner : sibling())
  return {
    kind: 'setSections',
    slides,
    sections: owner ? deck.sections.flatMap((item) => (item === owner ? sections : [item])) : sections,
  }
}

function relocate(
  deck: DeckReader,
  group: readonly SlideEntry[],
  section: Section,
  where: Where,
): readonly DeckChange[] | Refusal<'invalid'> {
  const rest = deck.sections.filter((s) => s.id !== section.id)
  let slot = where === 'start' ? 0 : rest.length
  if (typeof where !== 'string') {
    const target = slideAt(deck, 'before' in where ? where.before : where.after)
    if (isRefusal(target)) return target
    const index = rest.findIndex((s) => s.id === target.section)
    if (index < 0) return refuse('invalid', 'Choose a destination slide in a different section')
    slot = index + ('before' in where ? 0 : 1)
  }
  const sections = [...rest.slice(0, slot), section, ...rest.slice(slot)]
  const earlier = new Set(rest.slice(0, slot).map((s) => s.id))
  const preceding = deck.slides.findLast((s) => s.section !== undefined && earlier.has(s.section))
  const moves = group.map((member, i): DeckChange => ({
    kind: 'moveSlide',
    slide: member.id,
    after: group[i - 1]?.id ?? preceding?.id ?? 'start',
  }))
  return [...moves, { kind: 'setSections', sections, slides: [] }]
}

export const setSection = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'setSection',
  role: 'editor',
  refuses: ['invalid', 'deleted', 'not_allowed', 'unsupported'],
  says: 'Group adjacent slides. Rename, fold or reorder by full list. See Slide sections for IDs and first playable slide.',
  input,
  resolve: (deck, { slides, name, collapsed, where }, context) => {
    if (name === undefined && collapsed === undefined && where === undefined)
      return refuse('invalid', 'Specify a name, fold state or destination')
    const group = slidesAt(deck, slides)
    if (isRefusal(group)) return group
    const first = group[0],
      index = deck.slides.findIndex((slide) => slide.id === first.id)
    if (group.some((slide, i) => slide.id !== deck.slides[index + i]?.id || slide.section !== first.section))
      return refuse('invalid', 'Name consecutive slides from a single section in deck order')
    const owner = deck.sections.find((s) => s.id === first.section)
    const siblings = deck.slides.filter((s) => s.section === first.section)
    if (!owner || siblings.length !== group.length) {
      if (name === undefined || where !== undefined)
        return refuse('invalid', 'Name the new range or supply all slides of an existing section')
      if (!owner && deck.sections.length > 0) return refuse('invalid', 'Choose slides with a shared section heading')
      const section: Section = {
        id: Schema.decodeUnknownSync(UserText)(guid(context)),
        name: Schema.decodeUnknownSync(UserText)(name),
        ...(collapsed === true ? { collapsed: true } : {}),
      }
      return changes(deck, [create(deck, group, owner, section, context)])
    }
    const next: Section = {
      id: owner.id,
      name: name === undefined ? owner.name : Schema.decodeUnknownSync(UserText)(name),
      ...((collapsed ?? owner.collapsed) === true ? { collapsed: true } : {}),
    }
    if (where !== undefined) {
      const list = relocate(deck, group, next, where)
      return isRefusal(list) ? list : changes(deck, list)
    }
    return changes(deck, [
      { kind: 'setSections', sections: deck.sections.map((s) => (s === owner ? next : s)), slides: [] },
    ])
  },
  example: { slides: ['Slide 1'], name: 'Opening', collapsed: true },
})
