import { refuse, type Refusal } from '@office/core'
import { rectangle, type FontFace, type Instruction } from '@office/draw'
import { sizeFor, type FormField } from '../model/form-field.ts'

export function formDrawing(fields: readonly FormField[], page: number, face?: FontFace): Instruction[] | Refusal {
  const items: Instruction[] = []
  for (const field of fields)
    for (const widget of field.widgets) {
      if (widget.page !== page) continue
      const { left, bottom, right, top } = widget
      const width = right - left,
        height = top - bottom
      const colour = field.readOnly ? '#64748b' : '#264668'
      if (field.kind === 'radio' || field.kind === 'checkbox') {
        const selected = field.value === true || field.value === widget.on
        items.push({
          kind: 'path',
          path: rectangle(left + 1, bottom + 1, width - 2, height - 2),
          stroke: { width: 1, colour },
        })
        if (selected)
          items.push({
            kind: 'path',
            path: `M${left + 3} ${bottom + 3} L${right - 3} ${top - 3} M${left + 3} ${top - 3} L${right - 3} ${bottom + 3}`,
            stroke: { width: 1.5, colour },
          })
        continue
      }
      if (widget.framed)
        items.push({
          kind: 'path',
          path: rectangle(left + 1, bottom + 1, width - 2, height - 2),
          stroke: { width: 1, colour: '#000000' },
        })
      if (field.value === '') continue
      if (!face || face.key.bold || face.key.italic)
        return refuse('unsupported', 'Supply a regular PDF font for form answers')
      const text = String(field.value),
        size = sizeFor(widget, text)
      const y = -bottom - Math.floor((height - size) / 2) - 2
      const glyphs = Array.from(text, (c, from) => ({
        id: face.glyphOf(c.charCodeAt(0)),
        x: left + 3 + from * size * 0.6,
        y,
        advance: size * 0.6,
        from,
      }))
      if (glyphs.some((g) => g.id === 0)) return refuse('unsupported', 'Supply all the glyphs for PDF form answers')
      items.push({
        kind: 'group',
        matrix: [1, 0, 0, -1, 0, 0],
        inside: [{ kind: 'glyphs', font: face.key, size, colour: '#000000', text, glyphs }],
      })
    }
  return items
}
