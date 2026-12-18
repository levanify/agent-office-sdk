import type { Link } from '@office/draw'
import type { Element } from '@office/ooxml'
import type { DeckReader } from '../model/deck.ts'
import { markStretch } from '../model/link-fields.ts'
import { bodyText } from '../model/text-body.ts'
import type { Part } from './raw-edits.ts'

export interface OverLinks { readonly part: Part; readonly text: string; readonly link: Link | undefined }
export function overLinks({ margin: { links } }: Pick<DeckReader, 'margin'>, at: string, body: Element, typed: Part, put: string): OverLinks {
  const saved = bodyText(body)
  let { from, to } = typed, text = put, touched = links.find((link) => link.kind === 'derived_from' && link.at === at)
  for (const link of links) {
    const words = link.at.startsWith(`${at}/t_`) ? markStretch(body, link.at.slice(at.length + 1)) : undefined
    if (words === undefined || from >= words.to || to <= words.from) continue
    touched ??= link
    text = saved.slice(words.from, from) + text + saved.slice(to, words.to)
    from = Math.min(from, words.from)
    to = Math.max(to, words.to)
  }
  return { part: { from, to }, text, link: touched }
}
