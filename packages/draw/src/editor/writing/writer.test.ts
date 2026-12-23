import { describe, expect, it } from 'vitest'
import type { Spot, Stretch } from '../states/writing.ts'
import type { Words } from './covered-words.ts'
import { LastDraft } from './last-draft.ts'
import { Writer, type WritingHost } from './writer.ts'
import type { WrittenText } from './written-text.ts'

const at = (block: string, offset: number): Spot => ({ block, at: offset })
class Page implements WritingHost {
  readonly #lines = new Map([
    ['a', 'The margin fell'],
    ['b', 'and rose'],
    ['c', 'again in May'],
  ])
  readonly #told: string[] = []
  #refuses = false
  #kept: readonly { readonly words: string; readonly over: string }[] = []
  readonly writer: Writer = new Writer(this, at('a', 0))
  readonly #last = new LastDraft()
  get told(): readonly string[] {
    return this.#told
  }
  get lines(): ReadonlyMap<string, string> {
    return this.#lines
  }
  get kept() {
    return this.#kept
  }
  readonly refuse = (): void => {
    this.#refuses = true
  }
  readonly text = (): WrittenText => {
    const ids = [...this.#lines.keys()]
    return {
      textOf: (block) => this.#lines.get(block),
      beside: (block, by) => ids[ids.indexOf(block) + by],
      ends: () => ({ first: ids[0] ?? 'a', last: ids.at(-1) ?? 'a' }),
      order: (a, b) => ids.indexOf(a) - ids.indexOf(b),
      rightToLeft: () => false,
      caretOf: () => undefined,
      spotAt: () => undefined,
      framesOf: () => [],
      lineOf: ({ block }) => ({ from: 0, to: this.#lines.get(block)?.length ?? 0 }),
      upright: () => undefined,
    }
  }
  readonly mayWrite = (): boolean => true
  readonly pointOf = (): undefined => undefined
  readonly onScreen = (): undefined => undefined
  readonly scroller = (): undefined => undefined
  readonly reveal = (): void => undefined
  readonly begins = (block: string): void => {
    this.#last.keep(this.writer.draft)
    this.#told.push(`begins ${block}`)
  }
  readonly ends = (): void => {
    this.#told.push('ends')
  }
  readonly waits = (): boolean => false
  readonly fitted = (): void => {
    this.#told.push('fitted')
  }
  readonly write = (stretch: Stretch, words: string): Spot | undefined => {
    const {
      over: { from, to },
      text,
      typed,
    } = this.#last.written(this.text(), stretch, words)
    this.#told.push(`writes "${text}"`)
    this.#kept = [
      ...this.#kept,
      {
        words: typed.text,
        over: (this.#lines.get(typed.over.from.block) ?? '').slice(typed.over.from.at, typed.over.to.at),
      },
    ]
    if (this.#refuses) return undefined
    const start = (this.#lines.get(from.block) ?? '').slice(0, from.at),
      end = (this.#lines.get(to.block) ?? '').slice(to.at),
      ids = [...this.#lines.keys()]
    this.set(from.block, start + text + end)
    for (const id of ids.slice(ids.indexOf(from.block) + 1, ids.indexOf(to.block) + 1)) this.#lines.delete(id)
    this.writer.fileChanged()
    return at(from.block, from.at + text.length)
  }
  readonly enter = (): undefined => undefined
  readonly tab = (): boolean => false
  readonly erase = (): boolean => false
  #gone: readonly Words[] = []
  readonly lose = (words: Words): void => {
    this.#gone = [...this.#gone, words]
  }
  readonly lostIn = (): readonly Words[] => this.#gone
  readonly copied = (_over: Stretch, text: string): { readonly text: string; readonly html: string } => ({
    text,
    html: '',
  })
  readonly paste = ({ text }: { readonly text: string }): void => {
    this.writer.write(text)
  }
  readonly undo = (): void => undefined
  readonly redo = (): void => undefined
  readonly lost = (text: string): void => {
    this.#told.push(`lost "${text}"`)
  }
  readonly changed = (): void => {
    this.#last.keep(this.writer.draft)
  }
  readonly set = (block: string, text: string): void => {
    this.#lines.set(block, text)
  }
  readonly others = (block: string, text: string | undefined): void => {
    if (text === undefined) this.#lines.delete(block)
    else this.set(block, text)
    this.writer.fileChanged()
  }
  readonly type = (text: string): void => {
    const { from, to } = this.writer.over
    this.writer.send({
      kind: 'type',
      typed: {
        block: from.block,
        from: from.at,
        to: to.at,
        shown: this.writer.text.textOf(from.block) ?? '',
        text,
        caret: from.at + text.length,
        composing: undefined,
      },
    })
  }
}

describe('what is being typed', () => {
  it('W08 holds a paragraph only as long as something is being typed in it', () => {
    const page = new Page(),
      { writer } = page
    page.type('x')
    writer.erase('letterBefore')
    writer.settle()
    expect(page.told).toEqual(['begins a', 'ends'])
    page.type('y')
    writer.settle()
    expect(page.told.slice(2)).toEqual(['begins a', 'writes "y"', 'ends'])
    page.type('z')
    writer.drop()
    page.refuse()
    page.type('z')
    writer.settle()
    expect(page.told.slice(5)).toEqual(['begins a', 'ends', 'begins a', 'writes "z"', 'ends'])
    page.type('z')
    page.others('a', undefined)
    expect(page.told.slice(10)).toEqual(['begins a', 'lost "z"', 'ends'])
  })
  it('W08 says that it fits beside a change of somebody else only while it covers nothing of it', () => {
    const page = new Page(),
      { writer } = page
    writer.choose(at('a', 4), at('a', 10))
    writer.eraseChosen()
    page.others('b', 'and fell')
    page.others('a', 'So the margin fell')
    expect(page.told).toEqual(['begins a', 'fitted', 'fitted'])
    page.others('a', 'So the marvel fell')
    page.others('b', 'and rose')
    expect(page.told).toEqual(['begins a', 'fitted', 'fitted'])
  })
  it('W08 keeps the chosen text when a word begins to be composed over it', () => {
    const page = new Page(),
      { writer } = page
    writer.choose(at('a', 4), at('c', 5))
    writer.composeBegan()
    expect(page.told).toEqual([])
    expect(writer.words).toBe('margin fell\nand rose\nagain')
  })
})
describe('what is kept of typed words that may be refused', () => {
  const smile = '\u{1F600}',
    wink = '\u{1F609}',
    knight = '\u{1FA00}',
    acute = '\u0301'
  it.each([
    ['letters shared at the end', 'one', 'mine', 'mi'],
    ['letters shared at the start', 'one', 'only', 'ly'],
    ['letters shared at both ends', 'margin', 'maiden', 'ide'],
    ['a shorter word that only takes letters away', 'one', 'on', ''],
    ['a character whose first half is shared', `a${smile}b`, `a${wink}b`, wink],
    ['a character whose second half is shared', `a${smile}b`, `a${knight}b`, knight],
    ['an accent that is shared', `e${acute}`, `a${acute}`, `a${acute}`],
    ['a letter that only gets an accent', 'e', `e${acute}`, `e${acute}`],
  ])(
    'W08 L05 changes only whole letters that differ, and passes on every letter typed: %s',
    (_, old, typed, changed) => {
      const page = new Page(),
        { writer } = page
      page.set('a', old)
      writer.choose(at('a', 0), at('a', old.length))
      page.type(typed)
      writer.settle()
      expect(page.told).toEqual(['begins a', `writes "${changed}"`, 'ends'])
      expect(page.lines.get('a')).toBe(typed)
      expect(page.kept).toEqual([{ words: typed, over: old }])
    },
  )
  it('W08 changes nothing when the same word is typed again [cap:DO-01]', () => {
    const page = new Page(),
      { writer } = page
    writer.choose(at('a', 4), at('a', 10))
    page.type('margin')
    writer.settle()
    expect(page.told).toEqual(['begins a', 'ends'])
    expect(page.lines.get('a')).toBe('The margin fell')
  })
  it('W08 L05 passes on words that are pasted or typed over several paragraphs as they are [cap:DO-01]', () => {
    const page = new Page(),
      { writer } = page
    writer.choose(at('b', 4), at('b', 8))
    writer.write('rise')
    expect(page.kept).toEqual([{ words: 'rise', over: 'rose' }])
  })
})
describe('the clipboard answers later', () => {
  it('W09 cuts the words that were chosen, also when other words are chosen by then', () => {
    const page = new Page(),
      { writer } = page
    writer.choose(at('a', 4), at('a', 10))
    const taken = writer.taken()
    expect(taken?.clip.text).toBe('margin')
    writer.choose(at('b', 0), at('b', 3))
    page.others('a', 'So the margin fell')
    expect(taken?.erase()).toBe(true)
    expect([...page.lines.values()]).toEqual(['So the  fell', 'and rose', 'again in May'])
    expect(writer.words).toBe('and')
  })
  it('L03 copies no number that is lost, and cuts it all the same', () => {
    const page = new Page(),
      { writer } = page
    writer.choose(at('a', 0), at('b', 3))
    page.lose({ from: 4, to: 10 })
    const taken = writer.taken()
    expect(taken?.clip.text).toBe('The [number missing] fell\nand')
    expect(taken?.erase()).toBe(true)
    expect([...page.lines.values()].join('|')).not.toContain('margin')
  })
  it('W09 leaves words that somebody has changed since', () => {
    const page = new Page(),
      { writer } = page
    writer.choose(at('a', 4), at('a', 10))
    const taken = writer.taken()
    page.others('a', 'The profit fell')
    expect(taken?.erase()).toBe(false)
    expect(page.lines.get('a')).toBe('The profit fell')
  })
  it('W09 pastes where the paste was asked for, or not at all', () => {
    const page = new Page(),
      { writer } = page
    writer.choose(at('b', 4))
    const put = writer.pasteLater()
    writer.choose(at('a', 0), at('c', 2))
    page.others('b', 'So and rose')
    expect(put({ text: 'slowly ', html: '' })).toBe(true)
    expect([...page.lines.values()]).toEqual(['The margin fell', 'So and slowly rose', 'again in May'])
    const gone = writer.pasteLater()
    page.others('b', undefined)
    expect(gone({ text: 'x', html: '' })).toBe(false)
  })
})
