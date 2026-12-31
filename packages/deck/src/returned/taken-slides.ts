import { Schema } from 'effect'
import { longestRun, UserText } from '@office/core'
import type { Deck, DeckReader } from '../model/deck.ts'
import type { SlideId } from '../model/ids.ts'
import { addedSlide } from './added-slide.ts'
import type { SeenSlide } from './seen-slide.ts'
import type { Upload } from './taken-shape.ts'
const readUserText = Schema.decodeUnknownSync(UserText)

export interface SlideLists {
  readonly inOrder: readonly { readonly id: SlideId; readonly came: SeenSlide; readonly isNew: boolean }[]
  readonly gone: readonly SlideId[]
  readonly mineOfGave: readonly (SlideId | undefined)[]
}
export function takenOrder(upload: Upload, { inOrder }: SlideLists): void {
  const { taking } = upload,
    stayed = inOrder.filter((s) => !s.isNew),
    ranks = new Map(taking.mine.slides.map((s, i) => [s.id, i])),
    run = longestRun(stayed.map((s) => ranks.get(s.id) ?? 0))
  for (const [i, s] of stayed.entries())
    if (!run.has(i))
      taking.put(
        'moveSlides',
        [{ kind: 'moveSlide', slide: s.id, after: stayed[i - 1]?.id ?? 'start' }],
        'the order of the slides',
      )
  for (const [i, s] of inOrder.entries()) if (s.isNew) addedSlide(upload, s.came, s.id, inOrder[i - 1]?.id ?? 'start')
}
export const takenAway = ({ taking }: Upload, { gone }: SlideLists): void => {
  for (const slide of gone) taking.put('deleteSlides', [{ kind: 'removeSlide', slide }], 'a slide')
}

const sectionNames = (deck: DeckReader): readonly (string | undefined)[] =>
  deck.slides.map((s) => deck.sections.find((x) => x.id === s.section)?.name)
export function takenSections({ taking, gave, came, program }: Upload, { inOrder, mineOfGave }: SlideLists): void {
  if (came.sections.length === 0 && (gave.sections.length === 0 || !program.keepsItAll)) return
  const old = new Map(mineOfGave.flatMap((id, i) => (id === undefined ? [] : [[id, sectionNames(gave)[i]] as const]))),
    now = new Map(inOrder.map((s, i) => [s.id, sectionNames(came)[i]])),
    names = (deck: DeckReader): string => JSON.stringify(deck.sections.map((s) => s.name))
  const work: Deck = taking.work,
    held = new Map(work.slides.map((s, i) => [s.id, sectionNames(work)[i]]))
  if (
    names(gave) === names(came) &&
    [...now].every(([id, name]) => (old.has(id) ? old.get(id) === name : held.get(id) === name))
  )
    return
  const retained = new Set(came.sections.map((s) => s.id))
  const available = Map.groupBy(
    work.sections.filter((s) => !retained.has(s.id)),
    (s) => s.name,
  )
  const known = new Map(work.sections.map((s) => [s.id, s]))
  const sections = came.sections.map((s) => {
    const existing = known.get(s.id) ?? available.get(s.name)?.shift()
    return {
      id: existing?.id ?? readUserText(s.id),
      name: s.name,
      ...((existing ?? s).collapsed === true ? { collapsed: true as const } : {}),
    }
  })
  const slides = inOrder.flatMap((s, i) => {
    const at = came.sections.findIndex((x) => x.id === came.slides[i]?.section),
      section = sections[at]?.id
    return work.slide(s.id)?.section === section ? [] : [{ slide: s.id, section }]
  })
  if (slides.length > 0 || JSON.stringify(sections) !== JSON.stringify(work.sections))
    taking.put('setSlide', [{ kind: 'setSections', sections, slides }], 'the sections')
}
