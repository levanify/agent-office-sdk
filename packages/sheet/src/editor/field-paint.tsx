import type { ReactNode } from 'react'
import { bracketsAt, referencesInText, wordsIn } from './formula-words.ts'
import { referenceColours } from './grid-colours.data.ts'

interface Piece { readonly at: number; readonly text: string; readonly colour: string | undefined; readonly matched: boolean }
export function piecesOf(text: string, caret: number): readonly Piece[] {
  const words = wordsIn(text), colours = new Map(referencesInText(words).map((r) => [r.start, r.colour])), pair = bracketsAt(words, caret), pieces: Piece[] = []
  let at = 0
  for (const word of words) {
    const colour = colours.get(word.start), matched = pair?.some((w) => w.start === word.start) === true
    if (colour === undefined && !matched) continue
    if (word.start > at) pieces.push({ at, text: text.slice(at, word.start), colour: undefined, matched: false })
    pieces.push({ at: word.start, text: word.text, colour: colour === undefined ? undefined : referenceColours[colour % referenceColours.length], matched })
    at = word.end
  }
  return at < text.length ? [...pieces, { at, text: text.slice(at), colour: undefined, matched: false }] : pieces
}
export function Words({ text, caret }: { readonly text: string; readonly caret: number }): ReactNode {
  return piecesOf(text, caret).map((piece) => <span key={piece.at} data-matched={piece.matched ? 'yes' : undefined} style={piece.colour === undefined ? undefined : { color: piece.colour }}>{piece.text}</span>)
}
