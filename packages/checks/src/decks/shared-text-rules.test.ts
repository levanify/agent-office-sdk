import { readFile } from 'node:fs/promises'
import { isRefusal } from '@office/core'
import { deckPages, openSnapshot, read, readDeck, saveSnapshot, writeDeck } from '@office/deck'
import { loadFonts, type Instruction } from '@office/draw'
import { describe, expect, it } from 'vitest'
import { asFile, changedFile, filled, partsWith, TryDeck } from './try-deck.ts'

const start = filled().save(), one = { number: 48.2, shown: '$48.2m', mark: 'q/r_1|one' }, title = 'Slide 1/Title 1'
const textOf = (file: TryDeck): unknown => { const part = read(file.deck, { what: 'content', place: title, after: undefined, limit: 10, role: 'editor' }); return isRefusal(part) ? part.message : part.text?.map((x) => x.text) }

describe('rules that slides share with documents', () => {
  const ending = (state: 'changed' | 'gone', value = true): TryDeck => {
    const file = new TryDeck(start, { linked: one })
    file.does({ edit: 'linkTo', at: title, part: { find: '12%' }, artifact: 'a_1', address: 'Model!C12' })
    const reader = openSnapshot(file.save()), [link] = reader.margin.links
    if (link === undefined) throw new Error('No link')
    reader.margin.putLink(link.id, { ...link, state, ...(value ? {} : { value: null }) })
    return new TryDeck(saveSnapshot(reader), { linked: one, names: 'e' })
  }
  it('L01 F11 refuses to make a missing number look typed, also when somebody confirms it', () => {
    for (const file of [ending('gone'), ending('changed', false)]) for (const more of [{}, { oldIsFine: true }]) expect(file.tries({ edit: 'removeLink', at: file.deck.margin.links[0]?.id, ...more })).toMatchObject({ refused: 'missing_number' })
  })
  it('L01 F11 asks a person about a number that is out of date, and says where it came from after that', () => {
    const file = ending('changed'), had = file.deck.margin.sources.length
    expect(file.tries({ edit: 'removeLink', at: title })).toMatchObject({ refused: 'unconfirmed' })
    const before = file.save(), done = file.does({ edit: 'removeLink', at: title, oldIsFine: true })
    expect([file.deck.margin.links.length, file.deck.margin.sources.length - had, file.deck.margin.sources.some((s) => s.note === 'Typed from an unconfirmed result' && file.deck.addressOf(s.at) === title)]).toEqual([0, 1, true])
    file.shared.takeBack(done)
    expect(file.save()).toEqual(before)
  })
  it('D07 W01 finds words without regard to case where capital letters are longer than small ones', () => {
    const file = new TryDeck(start)
    file.does({ edit: 'setText', at: title, text: 'İ TAX 123' }, { edit: 'replaceText', find: 'tax', replacement: 'VAT', matchCase: false })
    expect(textOf(file)).toEqual(['İ VAT 123'])
  })
  it('P11 V11 leads nobody from a drawing to a file, a script or a share', async () => {
    const file = new TryDeck(start), fonts = await loadFonts((name) => readFile(new URL(`../../../draw/fonts/${name}`, import.meta.url)))
    file.does({ edit: 'setHyperlink', at: title, to: 'https://example.com/fine' })
    const flat = (all: readonly Instruction[]): readonly Instruction[] => all.flatMap((i) => ('inside' in i ? flat(i.inside) : [i])), led = (bytes: Uint8Array): readonly string[] => flat(deckPages(openSnapshot(bytes), fonts).page(0)?.instructions ?? []).flatMap((i) => (i.kind === 'link' ? [i.to] : []))
    expect(led(file.save())).toEqual(['https://example.com/fine'])
    for (const to of ['file:///etc/passwd', 'javascript:alert(1)', '\\\\server\\share', 'ms-word:ofe|u|https://example.com']) {
      const opened = readDeck(changedFile(asFile(file.deck), (_path, text) => text.replaceAll('https://example.com/fine', to)), 'Led').deck
      expect([led(saveSnapshot(opened)), partsWith(writeDeck(opened, { copy: 'clean' }).bytes, to)]).toEqual([[], []])
    }
  })
})
