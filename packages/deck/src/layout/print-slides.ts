import { skippedSlide } from '../model/slide-visibility.ts'
import { refuse, type Refusal, type SlideOutput } from '@office/core'
import {
  drawText,
  layoutText,
  ParagraphCache,
  plainParagraph,
  rectangle,
  type FontBook,
  type Instruction,
  type PageDrawing,
  type Pages,
  type PlacedLine,
} from '@office/draw'
import type { DeckReader } from '../model/deck.ts'
import { notesOf } from '../model/notes.ts'
import { printMaster } from '../model/print-master.ts'
import { deckPages } from './pages.ts'

const width = 612,
  height = 792,
  margin = 36,
  gap = 18
function fit(page: PageDrawing, x: number, y: number, w: number, h: number): Instruction {
  const factor = Math.min(w / page.width, h / page.height)
  return {
    kind: 'group',
    matrix: [factor, 0, 0, factor, x + (w - page.width * factor) / 2, y + (h - page.height * factor) / 2],
    inside: [{ kind: 'clip', path: rectangle(0, 0, page.width, page.height), inside: page.instructions }],
  }
}
function textIn(text: string, x: number, y: number, w: number, fonts: ParagraphCache, size: number) {
  const paragraphs = text
    .split(/\r?\n/)
    .map((part) =>
      plainParagraph([{ text: part, font: { family: 'Arial', bold: false, italic: false }, size, colour: '#202933' }]),
    )
  return layoutText(paragraphs, { frame: { x, y, width: w, height }, wrap: true, anchor: 'top' }, fonts)
}
function framed(pages: Pages, fields: ReturnType<typeof printMaster>, fonts: ParagraphCache): Pages {
  const stamp = (text: string, y: number) => {
    const field = textIn(text, margin, y, width - 2 * margin, fonts, 10)
    return field.lines.length <= 1 ? field : textIn(text, margin, y, width - 2 * margin, fonts, 7)
  }
  const fieldsOnPaper = [stamp(fields.header, 12), stamp(fields.footer, height - 23)]
  const printed = fieldsOnPaper.flatMap(drawText)
  return {
    ...pages,
    page: (i) => {
      const page = pages.page(i)
      return page === undefined
        ? undefined
        : {
            ...page,
            instructions: [...page.instructions, ...printed],
            notExact: [...page.notExact, ...fieldsOnPaper.flatMap((field) => field.notExact)],
          }
    },
  }
}
function handouts(slides: Pages, slots: number, fonts: ParagraphCache): Pages {
  const columns = slots === 2 ? 1 : 2,
    rows = slots / columns
  const w = (width - margin * 2 + gap) / columns - gap,
    h = (height - margin * 2 + gap) / rows - gap
  return {
    count: Math.ceil(slides.count / slots),
    media: slides.media,
    page: (index) => {
      const instructions: Instruction[] = [],
        notExact = new Set<string>()
      for (let slot = 0; slot < slots && index * slots + slot < slides.count; slot++) {
        const page = slides.page(index * slots + slot)
        if (page === undefined) return undefined
        const x = margin + (slot % columns) * (w + gap),
          y = margin + Math.floor(slot / columns) * (h + gap)
        const label = textIn('Slide ' + page.sourceNumber, x, y + h - gap, w, fonts, 10)
        instructions.push(fit(page, x, y, w, h - gap), ...drawText(label))
        for (const warning of [...page.notExact, ...label.notExact]) notExact.add(warning)
      }
      return instructions.length === 0
        ? undefined
        : { title: 'Handout ' + (index + 1), width, height, instructions, notExact: [...notExact] }
    },
  }
}
function speakers(deck: DeckReader, slides: Pages, fonts: ParagraphCache): Pages | Refusal {
  const sheets: PageDrawing[] = [],
    w = width - 2 * margin,
    preview = 312
  for (let i = 0; i < slides.count; i++) {
    const page = slides.page(i),
      entry = deck.slides[(page?.sourceNumber ?? 0) - 1]
    if (page === undefined || entry === undefined)
      return refuse('unsupported', 'Cannot draw a slide on its speaker page')
    const notes = textIn(notesOf(deck, entry.path), margin, 0, w, fonts, 12)
    let start = 0
    do {
      const first = start === 0,
        top = margin + gap * 2 + (first ? preview + gap : 0)
      const label = 'Slide ' + page.sourceNumber + (first ? '' : ' (continued)')
      const header = textIn(label, margin, margin, w, fonts, 14)
      const lines: PlacedLine[] = [],
        offset = notes.lines[start]?.top ?? 0
      for (let i = start; i < notes.lines.length; i++) {
        const placed = notes.lines[i]
        if (placed === undefined) break
        const y = top + placed.top - offset
        if (y + placed.line.height > height - margin) break
        lines.push({ ...placed, top: y })
      }
      if (lines.length === 0 && start < notes.lines.length)
        return refuse('invalid', 'A speaker note line cannot fit on a page')
      start += lines.length
      sheets.push({
        ...(first && page.sourceNumber !== undefined ? { sourceNumber: page.sourceNumber } : {}),
        title: label,
        width,
        height,
        notExact: [...page.notExact, ...header.notExact, ...notes.notExact],
        instructions: [
          ...drawText(header),
          ...(first ? [fit(page, margin, margin + gap * 2, w, preview)] : []),
          ...drawText({ ...notes, lines }),
        ],
      })
    } while (start < notes.lines.length)
  }
  return { count: sheets.length, page: (i) => sheets[i], media: slides.media }
}
export function printSlides(deck: DeckReader, fonts: FontBook | ParagraphCache, options: SlideOutput): Pages | Refusal {
  const cache = fonts instanceof ParagraphCache ? fonts : new ParagraphCache(fonts),
    all = deckPages(deck, cache, options.background)
  const requested = options.numbers ?? deck.slides.map((_, i) => i + 1)
  if (new Set(requested).size !== requested.length) return refuse('invalid', 'Give each slide number only once')
  const selected: number[] = []
  for (const number of requested) {
    const entry = deck.slides[number - 1]
    if (entry === undefined) return refuse('invalid', 'Choose slides between 1 and ' + all.count)
    if (options.includeHidden !== true && skippedSlide(deck.tree(entry.path))) continue
    selected.push(number)
  }
  if (selected.length === 0)
    return refuse('invalid', 'There are no slides to print. Select visible slides or include hidden slides')
  const slides: Pages = {
    count: selected.length,
    media: all.media,
    page: (i) => {
      const sourceNumber = selected[i],
        page = sourceNumber === undefined ? undefined : all.page(sourceNumber - 1)
      return page === undefined || sourceNumber === undefined ? undefined : { ...page, sourceNumber }
    },
  }
  switch (options.layout) {
    case 'notes': {
      const notes = speakers(deck, slides, cache)
      return 'refused' in notes ? notes : framed(notes, printMaster(deck, 'notes'), cache)
    }
    case 'handouts':
    case 'handouts2':
    case 'handouts4':
    case 'handouts6': {
      const fields = printMaster(deck, 'handout'),
        slots = options.layout === 'handouts' ? (fields.slots ?? 4) : Number(options.layout.slice(-1))
      return framed(handouts(slides, slots, cache), fields, cache)
    }
    case undefined:
    case 'slides':
      return slides
  }
}
