import { Schema } from 'effect'
import { isRefusal, refuse, UserText, type Context, type Refusal } from '@office/core'
import { linkFrom, newLink, type LinkedNumber } from '@office/draw'
import { bytesOfText, type Element } from '@office/ooxml'
import type { DeckChange } from './changes.ts'
import { contentMark } from './encoding.ts'
import { fieldFor } from './link-fields.ts'

export interface NumberShown {
  readonly change: DeckChange
  readonly field: (settings: Element | undefined) => Element
}
export function numberShown(context: Context, home: UserText, asked: LinkedNumber): NumberShown | Refusal<'invalid'> {
  const mark = `t_${contentMark(bytesOfText(context.ids.next()))}`,
    link = linkFrom(context, {
      ...asked,
      id: newLink(context.ids),
      at: Schema.decodeUnknownSync(UserText)(`${home}/${mark}`),
    })
  if (isRefusal(link)) return refuse('invalid', link.message, undefined, link.old)
  return { change: { kind: 'link', id: link.id, link }, field: (settings) => fieldFor(mark, link.shown, settings) }
}
