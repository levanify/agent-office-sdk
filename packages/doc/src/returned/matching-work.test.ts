import { element } from '@office/ooxml'
import { describe, expect, it } from 'vitest'
import { matched, wordsOf, type Unit } from './matched-blocks.ts'

const paragraph = element('w:p')
class Counted {
  #reads = 0
  get reads(): number { return this.#reads }
  readonly units = (texts: readonly string[]): readonly Unit[] => texts.map((text) => {
    const words = wordsOf(text), read = <T>(value: T): T => { this.#reads++; return value }
    return { blocks: [paragraph], field: undefined, line: { get print() { return read(text) }, get words() { return read(words) }, get id() { return read(undefined) } } }
  })
}
const different = (i: number): string => `Sentence number ${i} about the ${i % 7} regions`, kinds: Readonly<Record<string, readonly [(i: number) => string, (text: string, i: number) => readonly string[]]>> = {
  'a few paragraphs changed, came and went': [different, (text, i) => (i % 100 === 3 ? [] : i % 100 === 50 ? [`${text} in Word`] : i % 100 === 70 ? [text, `Added after ${i}`] : [text])],
  'every paragraph changed a little': [different, (text) => [`${text} today`]],
  'every paragraph says the same and some went': [() => 'See the appendix', (text, i) => (i % 100 === 3 ? [] : [text])],
  'everything was written anew': [different, (_, i) => [`Quite other words, line ${i}x, stand here`]],
}
function readsFor(size: number, [before, after]: readonly [(i: number) => string, (text: string, i: number) => readonly string[]]): number {
  const counted = new Counted(), old = Array.from({ length: size }, (_, i) => before(i))
  matched(counted.units(old), counted.units(old.flatMap(after)))
  return counted.reads
}
describe('F11 how much work it is to compare an upload', () => {
  it.each(Object.entries(kinds))('F11 looks at each paragraph about as often in a document twice as long when %s', (_, kind) => {
    expect(readsFor(4000, kind) / readsFor(2000, kind)).toBeLessThan(2.5)
  })
})
