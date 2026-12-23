import { isRefusal, refuse, type Context, type Refusal } from '@office/core'
import { firstSlideNumber } from './slide-numbers.ts'
import { element, withChildren, elementsOf, type Element } from '@office/ooxml'
import type { DeckChange } from './changes.ts'
import type { DeckReader } from './deck.ts'
import { surroundings } from './inherit.ts'
import { footFrom, placeholderFrom, withBody } from './new-slide.ts'
import { keptXml } from './parts.ts'
import { guid } from './sections.ts'
import { pieceChange } from './shape-changes.ts'
import { idOfShape, topOf } from './shape-tree.ts'
import { slidesAt } from './targets.ts'
import { makeRun, paragraphsOf, replaceWhole, withRuns } from './text-body.ts'
const names = { number: 'sldNum', date: 'dt', text: 'ftr' } as const

interface Footer {
  readonly slides?: readonly string[] | undefined
  readonly date?: string | boolean | undefined
  readonly text?: string | null | undefined
  readonly number?: boolean | { readonly format: string } | undefined
}
export function footerChanges(
  deck: DeckReader,
  input: Footer,
  context: Context,
  start = firstSlideNumber(deck),
): readonly DeckChange[] | Refusal<'invalid'> {
  const slides = input.slides === undefined ? deck.slides : slidesAt(deck, input.slides)
  if (isRefusal(slides)) return slides
  const list: DeckChange[] = [],
    today = `${Number(context.now.slice(5, 7))}/${Number(context.now.slice(8, 10))}/${context.now.slice(0, 4)}`
  for (const slide of slides) {
    const around = surroundings(deck, slide.path)
    let more = 0,
      last = topOf(around?.slide)
    for (const part of ['date', 'text', 'number'] as const) {
      const wanted = input[part],
        now = footFrom(around?.slide, names[part]),
        id = now === undefined ? undefined : idOfShape(now)
      if (wanted === undefined) continue
      if (wanted === false || wanted === null || wanted === '') {
        if (id !== undefined) list.push({ kind: 'removeShape', slide: slide.id, shape: id })
        continue
      }
      const content = (body: Element): Element => {
        const plain = replaceWhole(body, typeof wanted === 'string' ? wanted : '')
        if (typeof wanted === 'string') return plain
        const [first, ...rest] = paragraphsOf(plain),
          field = element('a:fld', { id: guid(context), type: part === 'date' ? 'datetime1' : 'slidenum' }, [
            element('a:rPr', { lang: 'en-US' }),
            element('a:t', {}, [part === 'date' ? today : String(start + (deck.numberOf(slide.id) ?? 1) - 1)]),
          ])
        const [before = '', after = ''] = typeof wanted === 'object' ? wanted.format.split('{n}') : []
        const runs = [
          ...(before === '' ? [] : [makeRun(before, undefined)]),
          field,
          ...(after === '' ? [] : [makeRun(after, undefined)]),
        ]
        return first === undefined
          ? plain
          : withChildren(
              plain,
              plain.children.flatMap((c) =>
                c === first ? [withRuns(first, runs)] : rest.some((r) => r === c) ? [] : [c],
              ),
            )
      }
      if (now !== undefined && id !== undefined) {
        list.push(
          pieceChange(slide.id, id, 'text', ...elementsOf(withBody(now, content)).filter((e) => e.name === 'p:txBody')),
        )
        continue
      }
      const from = footFrom(around?.layout, names[part]) ?? footFrom(around?.master, names[part]),
        shape = from === undefined ? undefined : placeholderFrom(from, around?.slide, more++, context)
      if (shape === undefined)
        return refuse(
          'invalid',
          `The layout of slide ${deck.numberOf(slide.id) ?? 0} has no place for the ${part === 'number' ? 'slide number' : part === 'date' ? 'date' : 'footer text'}`,
        )
      list.push({ kind: 'addShape', slide: slide.id, after: last, xml: keptXml(withBody(shape, content)) })
      last = idOfShape(shape)
    }
  }
  return list.length === 0
    ? refuse(
        'invalid',
        input.number === undefined && input.date === undefined && input.text === undefined
          ? 'Say what should change: number, date or text'
          : 'Those slides already have none of it',
      )
    : list
}
