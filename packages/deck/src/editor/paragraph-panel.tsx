import type { ReactNode } from 'react'
import { Amount, Chosen, Press, usePart } from '@office/draw/editor'
import { reparagraph } from './command-edits.ts'
import type { Open } from './panel-fields.tsx'
import { moveParagraphs } from './raw-edits.ts'
import type { SlideWriting } from './slide-writing.ts'

const patterns = ['1.', '1)', 'a.', 'A.', 'a)', 'i.', 'I.'] as const

function selected(writing: SlideWriting) {
  const { from, to } = writing.writer.over
  const first = Number(from.block) + 1,
    last = Number(to.block) + (to.at === 0 && from.block !== to.block ? 0 : 1)
  return { first, last, length: writing.paragraphs.length }
}

function move({ view }: Open, direction: 1 | -1) {
  const writing = view.writing
  if (!writing) return
  writing.writer.settle()
  const { first, last } = selected(writing)
  const paragraphs = Array.from({ length: last - first + 1 }, (_, i) => first + i)
  if (
    view.edit(
      [moveParagraphs(writing.at, paragraphs, first + direction)],
      direction === 1 ? 'Move paragraphs down' : 'Move paragraphs up',
    )
  ) {
    const start = String(first + direction - 1),
      end = last + direction - 1
    writing.writer.choose({ block: start, at: 0 }, { block: String(end), at: writing.paragraphs[end]?.length ?? 0 })
  }
}
export function ParagraphPanel({ view }: Open): ReactNode {
  const { text, canEdit } = usePart(view.followers, 'state', () => view.look)
  usePart(view.followers, 'state', () => view.writing?.writer.state)
  const selection = view.writing === undefined ? undefined : selected(view.writing)
  if (text === undefined) return null
  const off = !canEdit
  return (
    <>
      <div className="ao-pair">
        <Amount
          says="Space before"
          unit="pt"
          value={text.spaceBefore}
          off={off}
          least={0}
          most={1584}
          onDone={(spaceBefore) => reparagraph(view, { spaceBefore }, 'Paragraph spacing')}
        />
        <Amount
          says="Space after"
          unit="pt"
          value={text.spaceAfter}
          off={off}
          least={0}
          most={1584}
          onDone={(spaceAfter) => reparagraph(view, { spaceAfter }, 'Paragraph spacing')}
        />
      </div>
      <div className="ao-pair">
        <Amount
          says="Paragraph indent"
          unit="pt"
          value={text.indent}
          off={off}
          least={0}
          most={4032}
          onDone={(indent) => reparagraph(view, { indent }, 'Paragraph indent')}
        />
        <Amount
          says="Hanging indent"
          unit="pt"
          value={text.hanging}
          off={off}
          least={0}
          most={4032}
          onDone={(hanging) => reparagraph(view, { hanging }, 'Hanging indent')}
        />
      </div>
      <div className="ao-pair">
        <Amount
          says="Fixed line spacing"
          unit="pt"
          value={text.linePoints}
          off={off}
          least={1}
          most={1584}
          onDone={(points) => reparagraph(view, { lineSpacing: { points } }, 'Line spacing')}
        />
        <Chosen
          says="List style"
          value="choose"
          options={[
            { value: 'choose', says: text.bullet ?? 'No marker' },
            { value: 'inherit', says: 'Use template' },
            { value: 'none', says: 'None' },
            ...patterns.map((value) => ({ value, says: value })),
          ]}
          off={off}
          onChoose={(style) => {
            if (style === 'choose') return
            reparagraph(
              view,
              { bullet: style === 'inherit' ? null : style === 'none' ? 'none' : { numbers: style } },
              'List style',
            )
          }}
        />
      </div>
      {selection === undefined ? null : (
        <div className="ao-halves">
          <Press
            says="Move paragraphs up"
            look="plain"
            off={off || selection.first <= 1}
            onPress={() => move({ view }, -1)}
          />
          <Press
            says="Move paragraphs down"
            look="plain"
            off={off || selection.last >= selection.length}
            onPress={() => move({ view }, 1)}
          />
        </div>
      )}
    </>
  )
}
