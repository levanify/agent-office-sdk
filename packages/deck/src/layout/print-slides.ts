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
import {
  handoutCell,
  handoutGrids,
  notesFields,
  printMaster,
  type HandoutSlots,
  type PrintFields,
} from '../model/print-master.ts'
import { notesText, usualInk } from './notes-text.ts'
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
interface Look {
  readonly colour?: string
  readonly align?: 'right'
}
function textIn(
  text: string,
  x: number,
  y: number,
  w: number,
  fonts: ParagraphCache,
  size: number,
  { colour = usualInk, align }: Look = {},
) {
  const paragraphs = text
    .split(/\r?\n/)
    .map((part) =>
      plainParagraph(
        [{ text: part, font: { family: 'Arial', bold: false, italic: false }, size, colour }],
        align === undefined ? {} : { align },
      ),
    )
  return layoutText(paragraphs, { frame: { x, y, width: w, height }, wrap: true, anchor: 'top' }, fonts)
}
interface Around {
  readonly fields: PrintFields
  readonly ink: string
}
function framed(pages: Pages, around: (index: number) => Around, fonts: ParagraphCache): Pages {
  const stamp = (text: string, y: number, w: number, look: Look) => {
    const x = look.align === 'right' ? width - margin - w : margin,
      field = textIn(text, x, y, w, fonts, 10, look)
    return field.lines.length <= 1 ? field : textIn(text, x, y, w, fonts, 7, look)
  }
  return {
    ...pages,
    page: (i) => {
      const page = pages.page(i)
      if (page === undefined) return undefined
      const { fields, ink: colour } = around(i),
        whole = width - 2 * margin,
        half = (whole - gap) / 2
      const fieldsOnPaper = [
        stamp(fields.header, 12, fields.date === undefined ? whole : half, { colour }),
        ...(fields.date === undefined ? [] : [stamp(fields.date, 12, half, { colour, align: 'right' })]),
        stamp(fields.footer, height - 23, whole, { colour }),
      ]
      return {
        ...page,
        instructions: [...page.instructions, ...fieldsOnPaper.flatMap(drawText)],
        notExact: [...page.notExact, ...fieldsOnPaper.flatMap((field) => field.notExact)],
      }
    },
  }
}
const writing = 24
function linesBeside(x: number, y: number, w: number, h: number): Instruction {
  const path = Array.from({ length: Math.floor(h / writing) }, (_, i) => {
    const at = y + (i + 1) * writing
    return `M${x} ${at}L${x + w} ${at}`
  }).join('')
  return { kind: 'path', path, stroke: { colour: '#808080', width: 0.75 } }
}
function handouts(slides: Pages, slots: HandoutSlots, fonts: ParagraphCache): Pages {
  const grid = handoutGrids[slots],
    { columns, rows } = grid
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
        const [column, row] = handoutCell(grid, slot),
          x = margin + column * (w + gap),
          y = margin + row * (h + gap)
        const label = textIn('Slide ' + page.sourceNumber, x, y + h - gap, w, fonts, 10)
        instructions.push(fit(page, x, y, w, h - gap), ...drawText(label))
        if (grid.lined === true) instructions.push(linesBeside(x + w + gap, y, w, h - gap))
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
    around: Around[] = [],
    master = printMaster(deck, 'notes'),
    w = width - 2 * margin,
    preview = 312
  for (let i = 0; i < slides.count; i++) {
    const page = slides.page(i),
      entry = deck.slides[(page?.sourceNumber ?? 0) - 1]
    if (page === undefined || entry === undefined)
      return refuse('unsupported', 'Cannot draw a slide on its speaker page')
    const { text: notes, ink, background, notExact } = notesText(deck, entry, { width, height, margin }, fonts),
      fields = notesFields(deck, entry.path, master)
    let start = 0
    do {
      const first = start === 0,
        top = margin + gap * 2 + (first ? preview + gap : 0)
      const label = 'Slide ' + page.sourceNumber + (first ? '' : ' (continued)')
      const header = textIn(label, margin, margin, w, fonts, 14, { colour: ink })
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
      around.push({ fields, ink })
      sheets.push({
        ...(first && page.sourceNumber !== undefined ? { sourceNumber: page.sourceNumber } : {}),
        title: label,
        width,
        height,
        notExact: [...page.notExact, ...header.notExact, ...notExact],
        instructions: [
          ...background,
          ...drawText(header),
          ...(first ? [fit(page, margin, margin + gap * 2, w, preview)] : []),
          ...drawText({ ...notes, lines }),
        ],
      })
    } while (start < notes.lines.length)
  }
  return framed(
    { count: sheets.length, page: (i) => sheets[i], media: slides.media },
    (i) => around[i] ?? { fields: master, ink: usualInk },
    fonts,
  )
}
type HandoutLayout = Extract<SlideOutput['layout'], `handouts${string}`>
const handoutLayouts: Readonly<Record<HandoutLayout, HandoutSlots | undefined>> = {
  handouts: undefined,
  handouts2: 2,
  handouts3: 3,
  handouts4: 4,
  handouts6: 6,
  handouts9: 9,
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
    case 'notes':
      return speakers(deck, slides, cache)
    case 'handouts':
    case 'handouts2':
    case 'handouts3':
    case 'handouts4':
    case 'handouts6':
    case 'handouts9': {
      const fields = printMaster(deck, 'handout'),
        slots = handoutLayouts[options.layout] ?? fields.slots ?? 4
      return framed(handouts(slides, slots, cache), () => ({ fields, ink: usualInk }), cache)
    }
    case undefined:
    case 'slides':
      return slides
  }
}
