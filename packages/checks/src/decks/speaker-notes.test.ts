import { describe, expect, it } from 'vitest'
import { isRefusal } from '@office/core'
import { bytesOfText, checkPackage, OfficePackage, textOfBytes } from '@office/ooxml'
import { notesOf, readDeck, saveSnapshot, type DeckReader } from '@office/deck'
import { asFile, filled, partsWith, reopened, TryDeck, type Asked } from './try-deck.ts'
import { bothOrders } from './two-authors.ts'

const run = (text: string, look = ''): string => `<a:r><a:rPr lang="en-US"${look}</a:rPr><a:t>${text}</a:t></a:r>`, bold = ' b="1">', plain = '>', link = '><a:hlinkClick r:id="rIdWeb"/>'
const rich = [`<a:p>${run('Say ', plain)}${run('slowly', bold)}${run(' that sales grew', plain)}</a:p>`, `<a:p><a:pPr marL="171450" indent="-171450"><a:buChar char="&#8226;"/></a:pPr>${run('First point', plain)}</a:p>`, `<a:p><a:pPr marL="171450" indent="-171450"><a:buChar char="&#8226;"/></a:pPr>${run('See ', plain)}${run('the report', link)}</a:p>`]
function richNotes(): Uint8Array {
  const before = OfficePackage.open(asFile(filled().deck)), files = new Map<string, Uint8Array>(), home = before.paths.find((p) => /notesSlides\/[^/]+\.xml$/.test(p)) ?? ''
  for (const path of before.paths) files.set(path, before.bytes(path) ?? new Uint8Array())
  const change = (path: string, next: (xml: string) => string): void => { files.set(path, bytesOfText(next(textOfBytes(files.get(path) ?? new Uint8Array())))) }
  change(home, (xml) => xml.replace(/<a:p>(?:(?!<\/a:p>)[^])*Say this slowly[^]*?<\/a:p>/, rich.join('')))
  change(home.replace('notesSlides/', 'notesSlides/_rels/').concat('.rels'), (xml) => xml.replace('</Relationships>', '<Relationship Id="rIdWeb" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/report" TargetMode="External"/></Relationships>'))
  return saveSnapshot(readDeck(new OfficePackage(files).save()).deck)
}
const start = richNotes(), words = ['Say slowly that sales grew', 'First point', 'See the report'], notes = (deck: DeckReader, slide = 1): string => notesOf(deck, deck.slides[slide - 1]?.path ?? '')
const xmlOf = (deck: DeckReader): string => { const file = OfficePackage.open(asFile(deck)), path = partsWith(asFile(deck), 'the report').find((p) => p.includes('notesSlides/')) ?? ''; return textOfBytes(file.bytes(path) ?? new Uint8Array()) }
const says = (text: string, more: Readonly<Record<string, unknown>> = {}): Asked => ({ edit: 'setNotes', slide: 'Slide 1', text, ...more })
const looks = (xml: string): unknown => ({ bold: /b="1"[^>]*>(?:<[^>]*\/>)?<\/?a:[^>]*><a:t>slowly|b="1"[^]{0,40}<a:t>slowly/.test(xml), points: xml.match(/<a:buChar/g)?.length, link: /hlinkClick[^]{0,60}<a:t>the report/.test(xml) })

describe('speaker notes with a look of their own', () => {
  it('D11 keeps bold words, lists and links when one word of the notes changes, or a line comes or goes', () => {
    expect(notes(openedDeck(start))).toBe(words.join('\n'))
    for (const [text, points] of [[words.join('\n').replace('sales', 'profit'), 2], [['Good morning', ...words].join('\n'), 2], [[words[0], 'First point', 'A new point', words[2]].join('\n'), 3], [[words[0], words[2]].join('\n'), 1]] as const) {
      const file = new TryDeck(start)
      file.does(says(text))
      expect([text, notes(file.deck), looks(xmlOf(file.deck))]).toEqual([text, text, { bold: true, points, link: true }])
      expect(checkPackage(OfficePackage.open(asFile(file.deck)))).toEqual([])
      expect(notes(reopened(file.deck))).toBe(text)
    }
  })
  it('D11 changes a part of the notes that is named, and nothing else', () => {
    const file = new TryDeck(start), change = file.does(says('two thirds', { part: { find: 'the report' } })), after = file.save()
    expect(notes(file.deck)).toBe(words.join('\n').replace('the report', 'two thirds'))
    file.shared.takeBack(change)
    expect([notes(file.deck), looks(xmlOf(file.deck))]).toEqual([words.join('\n'), { bold: true, points: 2, link: true }])
    file.shared.replay(change)
    expect(file.save()).toEqual(after)
  })
  it('E03 keeps what two people write in different parts of the notes, and asks when it is the same part', () => {
    const [one = '', two = '', three = ''] = words, both = (ann: Asked, ben: Asked): unknown => { const done = bothOrders(start, [ann], [ben]); return isRefusal(done) ? done.message : [done.clash, done.same, done.clash ? [] : done.ended.map((e) => (isRefusal(e) ? e.message : notes(e)))] }
    const apart = `${one.replace('sales', 'profit')}\n${two}\nSee all of the report\nThe end`
    expect(both(says([one.replace('sales', 'profit'), two, three].join('\n')), says([one, two, 'See all of the report', 'The end'].join('\n')))).toEqual([false, true, [apart, apart]])
    expect(both(says([one, two, 'New', three].join('\n')), says([one, three].join('\n')))).toEqual([true, false, []])
    expect(both(says([one, two, three, 'x'].join('\n')), says([one, two, three, 'y'].join('\n')))).toEqual([true, false, []])
    expect(both(says('a', { part: { find: 'First' } }), says('b', { part: { find: 'point' } }))).toEqual([true, false, []])
  })
  it('D09 keeps the look of every paragraph of a shape when a line is put between them', () => {
    const file = filled()
    file.does({ edit: 'setText', at: 'Slide 1/Content Placeholder 2', text: 'Alpha\nBeta\nGamma' }, { edit: 'setTextStyle', at: 'Slide 1/Content Placeholder 2', part: { find: 'Beta' }, style: { bold: true } }, { edit: 'setText', at: 'Slide 1/Content Placeholder 2', text: 'Alpha\nNew\nBeta\nGamma' })
    expect(JSON.stringify(file.shapes(1).find((s) => s.name === 'Content Placeholder 2')?.element).match(/"b":"1"[^]*?"children":\["(\w+)"\]/g)?.map((m) => /\["(\w+)"\]$/.exec(m)?.[1])).toEqual(['Beta'])
  })
})
function openedDeck(snapshot: Uint8Array): DeckReader { return new TryDeck(snapshot).deck }
