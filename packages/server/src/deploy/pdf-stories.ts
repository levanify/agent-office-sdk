import { Schema } from 'effect'
import { isRefusal, ownData, placeFrom, refuse, type Refusal, type PdfReply, type Recorded } from '@office/core'
import { setTextBox, setTextStyle, setTextBounds, type PdfReader, type PdfSource } from '@office/pdf'
import type { ReadAsk, ReadPart } from '../artifacts/served-type.ts'
import { printOfContent } from '../store/together/transaction.ts'

export function readStory({ reader, managed }: PdfSource, ask: ReadAsk, place: string): ReadPart | Refusal {
  const page = Number(place.slice('pdf.text '.length))
  if (ask.what !== 'object' || !/^pdf\.text [1-9][0-9]*$/.test(place) || page > reader.count || ask.after !== undefined)
    return refuse('invalid', 'Use object with pdf.text and a valid page number')
  const id = managed?.targets[page - 1]
  if (managed === undefined || id === undefined || !managed.slots.has(id) || managed.hasImages(id))
    return refuse('unsupported', 'Choose a blank page or a page with an editable text box.')
  const view = reader.navigate({ page, zoom: 1 })
  if (isRefusal(view)) return view
  const item = reader.textBoxes().find((item) => item.id === id)
  const drawing = reader.render({ page })
  if (isRefusal(drawing)) return drawing
  const story: PdfReply['story'] =
    item === undefined
      ? undefined
      : {
          box: { ...item.box },
          size: item.size,
          text: item.text,
          font: item.font,
          fit: item.fit ?? 'strict',
          styles: (item.styles ?? []).map((style) => ({ ...style })),
          lines: item.lines.map((line) => ({ ...line })),
        }
  const pdf = {
    page,
    width: view.frame.width,
    height: view.frame.height,
    matrix: view.matrix,
    warnings: drawing.drawing.notExact,
    ...(story === undefined ? {} : { story }),
  }
  return {
    objects: [{ id, place, kind: story === undefined ? 'textSlot' : 'story', pdf }],
    marks: new Map([[placeFrom(id), printOfContent(item ?? null)]]),
  }
}
const readStoryTarget = ownData(Schema.Struct({ id: Schema.String }))
export function storySummary(source: PdfSource, recorded: Recorded) {
  const edited = new Set(
    recorded.edits.flatMap(({ edit, recorded }) =>
      edit === setTextBox.name || edit === setTextStyle.name || edit === setTextBounds.name
        ? [readStoryTarget(recorded).id]
        : [],
    ),
  )
  return (source.managed?.targets ?? []).flatMap((id, index) => {
    if (!edited.has(id)) return []
    const present = source.managed?.stories.has(id)
    return [
      {
        place: placeFrom(id),
        shownAt: placeFrom('page ' + (index + 1)),
        text: present ? 'Updated PDF text box' : 'Removed PDF text box',
        wrote: true as const,
      },
    ]
  })
}
export function storyDifferences(before: PdfReader, after: PdfReader) {
  const old = new Map(before.textBoxes().map((item) => [item.id, item]))
  const changes = []
  for (const item of after.textBoxes()) {
    const previous = old.get(item.id)
    old.delete(item.id)
    const place = placeFrom(item.id)
    if (previous?.text !== item.text)
      changes.push({
        place,
        category: setTextBox.name,
        detail: previous === undefined ? 'Added PDF text box' : 'Replaced PDF text',
      })
    if (previous !== undefined) {
      if (printOfContent(previous.styles ?? []) !== printOfContent(item.styles ?? []))
        changes.push({ place, category: setTextStyle.name, detail: 'Updated PDF text style' })
      if (printOfContent(previous.box) !== printOfContent(item.box) || previous.fit !== item.fit)
        changes.push({ place, category: setTextBounds.name, detail: 'Moved or resized PDF text' })
    }
  }
  for (const id of old.keys())
    changes.push({ place: placeFrom(id), category: setTextBox.name, detail: 'Removed PDF text box' })
  return changes
}
