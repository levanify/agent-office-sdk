import type { Piece } from './format-code.ts'

export interface Skip { readonly at: number; readonly like: string }
export interface Fill { readonly at: number; readonly character: string }

export class ShownText {
  #text = ''
  #fill: Fill | undefined
  readonly #skips: Skip[] = []
  get shown(): string { return this.#text }
  get fill(): Fill | undefined { return this.#fill }
  get skips(): readonly Skip[] { return this.#skips }
  readonly text = (text: string): void => { this.#text += text }
  readonly blank = (like: string): void => { this.#skips.push({ at: this.#text.length, like }); this.#text += ' ' }
  readonly piece = (piece: Piece): void => {
    if (piece.kind === 'text') this.text(piece.text)
    else if (piece.kind === 'skip') this.blank(piece.like)
    else if (piece.kind === 'fill') this.#fill = { at: this.#text.length, character: piece.character }
  }
}
