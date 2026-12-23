import type { ReactNode } from 'react'
import { Part, Tick, usePartOfFile, Written } from '@office/draw/editor'
import { showOf, type SlideRange } from '../model/slide-show.ts'
import type { Open } from './panel-fields.tsx'
import { setShow } from './raw-edits.ts'

function rangeIn(text: string): SlideRange | undefined {
  const [, first, last] = /^(\d{1,5})(?:\s*(?:-|–|to)\s*(\d{1,5}))?$/.exec(text.trim()) ?? []
  return first === undefined ? undefined : { from: Number(first), to: Number(last ?? first) }
}
export function ShowPanel({ view }: Open): ReactNode {
  const off = usePartOfFile(view.host, () => !view.canEdit),
    loop = usePartOfFile(view.host, ({ reader }) => showOf(reader).loop),
    range = usePartOfFile(view.host, ({ reader }) => {
      const { slides } = showOf(reader)
      return slides === undefined ? '' : `${slides.from}-${slides.to}`
    })
  if (!view.can('setShow')) return null
  return (
    <Part title="Whole show">
      <Tick
        says="Repeat until stopped"
        on={loop}
        off={off}
        onTurn={(on) => {
          view.edit([setShow({ loop: on })], on ? 'Repeat the show' : 'Show the slides once')
        }}
      />
      <Written
        says="Slides in the show"
        value={range}
        off={off}
        hint="Every slide, or 2-4"
        onDone={(text) => {
          const slides = text.trim() === '' ? null : rangeIn(text)
          if (slides === undefined) view.say('Enter a first and last slide number, such as 2-4')
          else view.edit([setShow({ slides })], 'Choose the slides of the show')
        }}
      />
    </Part>
  )
}
