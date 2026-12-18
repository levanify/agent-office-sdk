import { z } from 'zod'
import { defineEdit, isRefusal, refuse } from '@office/core'
import { element, withChildren, elementsOf, type Element } from '@office/ooxml'
import type { DeckChange } from '../../model/changes.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { surroundings } from '../../model/inherit.ts'
import { footFrom, placeholderFrom, withBody } from '../../model/new-slide.ts'
import { keptXml } from '../../model/parts.ts'
import { guid } from '../../model/sections.ts'
import { pieceChange } from '../../model/shape-changes.ts'
import { freeNumber, idOfShape, topOf } from '../../model/shape-tree.ts'
import { At, changes, slidesAt } from '../../model/targets.ts'
import { paragraphsOf, replaceWhole, withRuns } from '../../model/text-body.ts'
import { asChanges } from '../undo/put-back.ts'

const names = { number: 'sldNum', date: 'dt', text: 'ftr' } as const
export const setFooter = defineEdit<DeckReader, Deck>()({
  ...asChanges, name: 'setFooter', role: 'editor', refuses: ['deleted'], says: 'Shows or hides the slide number, the date and the footer text',
  input: z.strictObject({ slides: z.array(At).min(1).max(1_000).optional().describe('Left out means every slide'), number: z.boolean().optional(), date: z.union([z.boolean(), z.string().min(1).max(200)]).optional().describe('true for the date of the day, or a fixed text. false takes it away'), text: z.string().max(2_000).nullable().optional() }),
  resolve: (deck, input, context) => {
    const slides = input.slides === undefined ? deck.slides : slidesAt(deck, input.slides)
    if (isRefusal(slides)) return slides
    const list: DeckChange[] = [], today = `${Number(context.now.slice(5, 7))}/${Number(context.now.slice(8, 10))}/${context.now.slice(0, 4)}`
    for (const slide of slides) {
      const around = surroundings(deck, slide.path)
      let number = freeNumber(around?.slide), last = topOf(around?.slide)
      for (const part of ['date', 'text', 'number'] as const) {
        const wanted = input[part], now = footFrom(around?.slide, names[part]), id = now === undefined ? undefined : idOfShape(now)
        if (wanted === undefined) continue
        if (wanted === false || wanted === null || wanted === '') { if (id !== undefined) list.push({ kind: 'removeShape', slide: slide.id, shape: id }); continue }
        const content = (body: Element): Element => {
          const plain = replaceWhole(body, typeof wanted === 'string' ? wanted : '')
          if (typeof wanted === 'string') return plain
          const [first, ...rest] = paragraphsOf(plain), field = element('a:fld', { id: guid(context), type: part === 'date' ? 'datetime1' : 'slidenum' }, [element('a:rPr', { lang: 'en-US' }), element('a:t', {}, [part === 'date' ? today : String(deck.numberOf(slide.id) ?? 1)])])
          return first === undefined ? plain : withChildren(plain, plain.children.flatMap((c) => (c === first ? [withRuns(first, [field])] : rest.some((r) => r === c) ? [] : [c])))
        }
        if (now !== undefined && id !== undefined) { list.push(pieceChange(slide.id, id, 'text', ...elementsOf(withBody(now, content)).filter((e) => e.name === 'p:txBody'))); continue }
        const from = footFrom(around?.layout, names[part]) ?? footFrom(around?.master, names[part]), shape = from === undefined ? undefined : placeholderFrom(from, number++, context)
        if (shape === undefined) return refuse('invalid', `The layout of slide ${deck.numberOf(slide.id) ?? 0} has no place for the ${part === 'number' ? 'slide number' : part === 'date' ? 'date' : 'footer text'}`)
        list.push({ kind: 'addShape', slide: slide.id, after: last, xml: keptXml(withBody(shape, content)) })
        last = idOfShape(shape)
      }
    }
    return list.length === 0 ? refuse('invalid', input.number === undefined && input.date === undefined && input.text === undefined ? 'Say what should change: number, date or text' : 'Those slides already have none of it') : changes(list)
  },
  example: { number: true, text: 'Confidential' },
})
