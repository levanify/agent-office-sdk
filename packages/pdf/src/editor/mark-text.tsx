import type { FileHost } from '@office/core'
import { useRead } from '@office/draw/editor'
import { useState, type ReactNode } from 'react'
import type { PdfDocument } from '../model/pdf-document.ts'
interface Props {
  readonly host: FileHost<PdfDocument>
  readonly selection:
    { readonly page: number; readonly match: { readonly quads: readonly (readonly number[])[] } } | undefined
  readonly revision: number
  readonly disabled: boolean
}
export function MarkText({ host, selection, revision, disabled }: Props): ReactNode {
  const [color, paint] = useState('#ffce33')
  const [thickness, width] = useState('1')
  const [error, report] = useState<string>()
  const allowed = useRead(host, (v) => v.role === 'owner' || v.role === 'editor')
  if (!allowed || selection === undefined || !['highlight', 'underline', 'strike'].some((name) => host.canDo?.(name)))
    return null
  const {
    page,
    match: { quads },
  } = selection
  function apply(edit: 'highlight' | 'underline' | 'strike') {
    const points = Number(thickness)
    if (edit !== 'highlight' && (!Number.isFinite(points) || points < 0.25 || points > 4))
      return report('Use a line width between 0.25 and 4 points.')
    const style = edit === 'highlight' ? { color } : { style: { color, thickness: points } }
    const problem = host.edit([{ edit, revision, page, quads, ...style }], 'Mark selected PDF text', revision)
    report(problem?.refusal.message)
  }
  return (
    <div className="pdf-image-placement">
      <label>
        Mark color <input type="color" value={color} onChange={(event) => paint(event.currentTarget.value)} />
      </label>
      <label>
        Line width{' '}
        <input type="number" step="any" value={thickness} onChange={(event) => width(event.currentTarget.value)} /> pt
      </label>
      {(
        [
          ['highlight', 'Highlight match'],
          ['underline', 'Underline match'],
          ['strike', 'Strike through match'],
        ] as const
      ).map(([name, label]) =>
        host.canDo?.(name) ? (
          <button type="button" key={name} disabled={disabled} onClick={() => apply(name)}>
            {label}
          </button>
        ) : null,
      )}
      {error === undefined ? null : <span role="alert">{error}</span>}
    </div>
  )
}
