import { nothingChosen, type Spot, type Writing } from '../states/writing.ts'
import { letterAfter, letterBefore, wordAfter, wordBefore } from './steps.ts'
import { stretchOf, type WrittenText } from './written-text.ts'

export type Going = 'left' | 'right' | 'before' | 'after' | 'wordLeft' | 'wordRight' | 'up' | 'down' | 'screenUp' | 'screenDown' | 'lineStart' | 'lineEnd' | 'paragraphStart' | 'paragraphEnd' | 'paragraphUp' | 'paragraphDown' | 'start' | 'end'
export type WordStop = 'end' | 'start'
export interface Gone { readonly to: Spot; readonly column: number | undefined }

function besideBlock(text: WrittenText, { block, at }: Spot, by: 1 | -1): Spot {
  const next = text.beside(block, by)
  return next === undefined ? { block, at } : { block: next, at: by > 0 ? 0 : (text.textOf(next) ?? '').length }
}
export function stepFrom(text: WrittenText, from: Spot, by: 1 | -1, unit: 'letter' | 'word', stops: WordStop): Spot {
  const words = text.textOf(from.block) ?? ''
  if (by > 0 ? from.at >= words.length : from.at <= 0) return besideBlock(text, from, by)
  const at = unit === 'letter' ? (by > 0 ? letterAfter(words, from.at) : letterBefore(words, from.at)) : by > 0 ? wordAfter(words, from.at, stops) : wordBefore(words, from.at)
  return { block: from.block, at }
}
function upright(text: WrittenText, from: Spot, column: number | undefined, by: 1 | -1, how: 'line' | 'screen'): Gone {
  const x = column ?? text.caretOf(from)?.x ?? 0, to = text.upright(from, x, by, how)
  return { to: to ?? (by > 0 ? { block: from.block, at: text.lineOf(from).to } : { block: from.block, at: text.lineOf(from).from }), column: x }
}
export function goFrom(text: WrittenText, state: Writing, going: Going, more: boolean, stops: WordStop): Gone {
  const { head, column } = state, plain = (to: Spot): Gone => ({ to, column: undefined }), words = text.textOf(head.block) ?? '', back = text.rightToLeft(head.block)
  switch (going) {
    case 'left': case 'right': case 'before': case 'after': {
      const on = going === 'after' || (going === 'right') !== back && going !== 'before', { from, to } = stretchOf(text, state)
      return plain(!more && !nothingChosen(state) ? (on ? to : from) : stepFrom(text, head, on ? 1 : -1, 'letter', stops))
    }
    case 'wordLeft': case 'wordRight': return plain(stepFrom(text, head, (going === 'wordRight') === back ? -1 : 1, 'word', stops))
    case 'up': case 'down': { const { from, to } = stretchOf(text, state); return upright(text, more || nothingChosen(state) ? head : going === 'up' ? from : to, column, going === 'up' ? -1 : 1, 'line') }
    case 'screenUp': case 'screenDown': return upright(text, head, column, going === 'screenUp' ? -1 : 1, 'screen')
    case 'lineStart': return plain({ block: head.block, at: text.lineOf(head).from })
    case 'lineEnd': { const { to } = text.lineOf(head); return plain(to >= words.length ? { block: head.block, at: to } : /[\v\f]/.test(words.charAt(to - 1)) ? { block: head.block, at: to - 1 } : { block: head.block, at: to, endOfLine: true }) }
    case 'paragraphStart': return plain({ block: head.block, at: 0 })
    case 'paragraphEnd': return plain({ block: head.block, at: words.length })
    case 'paragraphUp': { const before = head.at > 0 ? head.block : text.beside(head.block, -1) ?? head.block; return plain({ block: before, at: 0 }) }
    case 'paragraphDown': { const next = text.beside(head.block, 1); return plain(next === undefined ? { block: head.block, at: words.length } : { block: next, at: 0 }) }
    case 'start': return plain({ block: text.ends(head.block).first, at: 0 })
    case 'end': { const { last } = text.ends(head.block); return plain({ block: last, at: (text.textOf(last) ?? '').length }) }
  }
}
