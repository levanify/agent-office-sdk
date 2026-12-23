import type { PictureCutter } from '@office/draw'
import { refuse, type Refusal } from '@office/core'
import { BrokenXml, isCompound, NotAnOfficeFile, readCompound } from '@office/ooxml'
import type { DeckReader } from '../model/deck.ts'
import type { TextFit } from '../model/read-body.ts'
import { readDeck, type OpenedDeck } from './read-deck.ts'
import { readPpt } from './read-ppt.ts'
import { saveSnapshot } from './snapshot.ts'
import { formOf, usualForm, type DeckForm } from '../model/deck-forms.ts'
import { writeDeck } from './write-deck.ts'

export interface Arrived {
  readonly snapshot: Uint8Array
  readonly notes: readonly string[]
}
export interface NotCurrent {
  readonly place: string
  readonly state: 'may_be_old' | 'out_of_date' | 'missing'
  readonly lastKnown?: string | number | null
}
export interface Left {
  readonly bytes: Uint8Array
  readonly type: string
  readonly ending: string
  readonly notes?: readonly string[]
  readonly notCurrent: readonly NotCurrent[]
}

function opened(bytes: Uint8Array, title: string): OpenedDeck {
  const streams = isCompound(bytes) ? readCompound(bytes) : undefined
  return streams === undefined || streams.has('EncryptedPackage') ? readDeck(bytes, title) : readPpt(streams, title)
}
export function readOffice(bytes: Uint8Array, name: string): Arrived | Refusal {
  try {
    const { deck, notes } = opened(bytes, name.replace(/\.[^.]+$/, ''))
    return { snapshot: saveSnapshot(deck), notes }
  } catch (problem) {
    if (problem instanceof NotAnOfficeFile) return refuse('invalid', problem.message)
    if (problem instanceof BrokenXml)
      return refuse('invalid', `${name} is damaged, so we cannot read it. ${problem.message}`)
    throw problem
  }
}
const states: ReadonlyMap<string, NotCurrent['state']> = new Map([
  ['changed', 'out_of_date'],
  ['gone', 'missing'],
  ['not_checked_yet', 'may_be_old'],
])
const notCurrent = (deck: DeckReader): readonly NotCurrent[] =>
  deck.margin.links.flatMap((l) => {
    const state = states.get(l.state),
      place = deck.addressOf(l.at)
    return state === undefined || place === undefined ? [] : [{ place, state, lastKnown: l.value ?? l.shown }]
  })
const whole = (full: boolean, form: DeckForm): DeckForm => (full ? form : (formOf(form.plain) ?? usualForm))
export function writeOffice(
  deck: DeckReader,
  {
    copy,
    format,
    fits,
    cut,
    title,
  }: {
    readonly copy: 'full' | 'clean' | 'numbers'
    readonly format: 'office' | 'csv' | 'tsv'
    readonly place: string | undefined
    readonly fits?: readonly TextFit[]
    readonly cut?: PictureCutter
    readonly title?: string
  },
): Left | Refusal {
  if (format !== 'office') return refuse('invalid', 'A deck cannot be a csv or tsv file. Ask for office, pdf or png')
  const full = copy === 'full',
    { type, ending } = whole(full, formOf(deck.part(deck.main)?.type ?? '') ?? usualForm),
    { bytes, notes } = writeDeck(deck, { copy: full ? 'full' : 'clean', fits, cut, title })
  return {
    bytes,
    ...(notes.length === 0 ? {} : { notes }),
    type,
    ending,
    notCurrent: notCurrent(deck),
  }
}
