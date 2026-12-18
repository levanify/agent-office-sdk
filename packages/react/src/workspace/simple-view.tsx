import { useState, type ReactNode } from 'react'
import type { HasMargin } from '@office/draw'
import { useFile } from '@office/draw/editor'
import type { Content } from '../connection/papers.ts'
import { Loads } from '../controls/loads.tsx'
import { useConnection } from '../hooks/use-office.ts'
import { ValueOf } from '../review/change-value.tsx'
import type { EditorProps } from './opening.tsx'

export function SimpleView({ host }: EditorProps<HasMargin>): ReactNode {
  const { id, revision } = useFile(host), { papers } = useConnection(), [place, setPlace] = useState<string | undefined>(undefined)
  return <div className="ao-simple">
    <Loads key={revision} from={papers.outline.of(`${id} ${revision}`)} says="Getting the parts of the file">{(outline) => {
      const parts = outline.filter((part) => part.id !== undefined), chosen = place ?? parts[0]?.place
      return <>
        <nav aria-label="Parts of this file">{parts.map((part) => <button key={part.place} type="button" className="ao-item" aria-current={part.place === chosen ? 'page' : undefined} onClick={() => { setPlace(part.place); host.here(part.place) }}>{part.title}</button>)}</nav>
        {chosen === undefined ? <p className="ao-empty">There is nothing in this file yet</p> : <Loads key={chosen} from={papers.content.of(`${id} ${revision} ${chosen}`)} says="Getting what is in it">{(content) => <Shown content={content} />}</Loads>}
      </>
    }}</Loads>
  </div>
}
function Shown({ content }: { readonly content: Content }): ReactNode {
  return <div className="ao-simple-content">
    {content.text.map((part) => <p key={part.place} data-kind={part.kind}>{part.text}</p>)}
    {content.rows.length === 0 ? null : <table><tbody>{content.rows.map((row) => <tr key={row.key}>{row.cells.map((cell) => <td key={cell.key}><ValueOf cell={cell.shown} /></td>)}</tr>)}</tbody></table>}
    {content.more ? <p className="ao-hint">There is more in this part</p> : null}
  </div>
}
