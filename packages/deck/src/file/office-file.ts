import type { PictureCutter } from '@office/draw'
import { refuse, type Refusal } from '@office/core'
import { BrokenXml, NotAnOfficeFile } from '@office/ooxml'
import type { DeckReader } from '../model/deck.ts'
import type { TextFit } from '../model/read-body.ts'
import { readDeck } from './read-deck.ts'
import { saveSnapshot } from './snapshot.ts'
import { writeDeck } from './write-deck.ts'

export interface Arrived { readonly snapshot: Uint8Array; readonly notes: readonly string[] }
export interface NotCurrent { readonly place: string; readonly state: 'may_be_old' | 'out_of_date' | 'missing'; readonly lastKnown?: string | number | null }
export interface Left { readonly bytes: Uint8Array; readonly type: string; readonly ending: string; readonly notCurrent: readonly NotCurrent[] }
export const endings = ['pptx', 'pptm', 'potx', 'potm', 'ppsx', 'ppsm'] as const

export function readOffice(bytes: Uint8Array, name: string): Arrived | Refusal {
  try {
    const { deck, notes } = readDeck(bytes, name.replace(/\.[^.]+$/, ''))
    return { snapshot: saveSnapshot(deck), notes }
  } catch (problem) {
    if (problem instanceof NotAnOfficeFile) return refuse('invalid', problem.message)
    if (problem instanceof BrokenXml) return refuse('invalid', `${name} is damaged, so we cannot read it. ${problem.message}`)
    throw problem
  }
}
const states: ReadonlyMap<string, NotCurrent['state']> = new Map([['changed', 'out_of_date'], ['gone', 'missing'], ['not_checked_yet', 'may_be_old']])
const notCurrent = (deck: DeckReader): readonly NotCurrent[] => deck.margin.links.flatMap((l) => { const state = states.get(l.state), place = deck.addressOf(l.at); return state === undefined || place === undefined ? [] : [{ place, state, lastKnown: l.value ?? l.shown }] })
const forms: readonly { readonly says: string; readonly type: string; readonly ending: string }[] = [
  { says: 'presentation.macroEnabled', type: 'application/vnd.ms-powerpoint.presentation.macroEnabled.12', ending: 'pptm' }, { says: 'template.macroEnabled', type: 'application/vnd.ms-powerpoint.template.macroEnabled.12', ending: 'potm' },
  { says: 'slideshow.macroEnabled', type: 'application/vnd.ms-powerpoint.slideshow.macroEnabled.12', ending: 'ppsm' }, { says: 'presentationml.template', type: 'application/vnd.openxmlformats-officedocument.presentationml.template', ending: 'potx' },
  { says: 'presentationml.slideshow', type: 'application/vnd.openxmlformats-officedocument.presentationml.slideshow', ending: 'ppsx' },
]
export function writeOffice(deck: DeckReader, { copy, format, fits, cut }: { readonly copy: 'full' | 'clean' | 'numbers'; readonly format: 'office' | 'csv'; readonly place: string | undefined; readonly fits?: readonly TextFit[]; readonly cut?: PictureCutter }): Left | Refusal {
  if (format === 'csv') return refuse('invalid', 'A deck cannot be a csv file. Ask for office, pdf or png')
  const full = copy === 'full', main = deck.part(deck.main)?.type ?? '', said = full ? main : main.replace(/vnd\.ms-powerpoint\.(\w+)\.macroEnabled/, 'presentationml.$1'), { type, ending } = forms.find((f) => said.includes(f.says)) ?? { type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation', ending: 'pptx' }
  return { bytes: writeDeck(deck, { copy: full ? 'full' : 'clean', fits, cut }).bytes, type, ending, notCurrent: notCurrent(deck) }
}
