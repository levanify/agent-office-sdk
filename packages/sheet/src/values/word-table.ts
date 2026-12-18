import { wordKey } from './comparing.ts'
import { hashed } from './hashing.ts'

const none = 0, fewestPlaces = 64
function wider(list: Int32Array, size: number): Int32Array {
  const made = new Int32Array(size)
  made.set(list)
  return made
}
export class WordTable {
  #newest: Int32Array = new Int32Array(fewestPlaces)
  #older: Int32Array = new Int32Array(fewestPlaces)
  #hashes: Int32Array = new Int32Array(fewestPlaces)
  add(text: string, code: number): void {
    if (code >= this.#older.length) this.#widen(code)
    this.#hashes[code] = hashed(wordKey(text))
    this.#place(code)
  }
  maybeAlike(text: string): readonly number[] {
    const hash = hashed(wordKey(text)) | 0, found: number[] = []
    for (let code = this.#newest[hash & this.#newest.length - 1] ?? none; code !== none; code = this.#older[code] ?? none) if (this.#hashes[code] === hash) found.push(code)
    return found
  }
  #place(code: number): void {
    const place = (this.#hashes[code] ?? 0) & this.#newest.length - 1
    this.#older[code] = this.#newest[place] ?? none
    this.#newest[place] = code
  }
  #widen(code: number): void {
    let size = this.#newest.length
    while (size <= code) size *= 2
    this.#newest = new Int32Array(size)
    this.#older = wider(this.#older, size)
    this.#hashes = wider(this.#hashes, size)
    for (let known = 1; known < code; known++) this.#place(known)
  }
}
