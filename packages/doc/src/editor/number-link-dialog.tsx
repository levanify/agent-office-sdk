import { useState, type ReactNode } from 'react'
import { z } from 'zod'
import { Press, Question } from '@office/draw/editor'
import type { DocView } from './doc-view.ts'
import { wordsHere } from './link-target.ts'
import { numberFormats } from './names.data.ts'
import { Chosen, Entry, type Open } from './panel-fields.tsx'
import { linkTo } from './raw-edits.ts'

const Found = z.object({ results: z.array(z.object({ id: z.string(), type: z.string(), title: z.string() })) })
interface FileFound { readonly id: string; readonly title: string }
async function search(view: DocView, query: string): Promise<readonly FileFound[]> {
  const { results } = await view.host.ask('search', { ...(query === '' ? {} : { query }), type: 'spreadsheet' }, Found), titles = new Map(results.filter((r) => r.type === 'spreadsheet').map((r) => [r.id, r.title]))
  return [...titles].map(([id, title]) => ({ id, title }))
}
export function NumberLinkDialog({ view }: Open): ReactNode {
  const [here] = useState(() => wordsHere(view, false)), [query, setQuery] = useState(''), [found, setFound] = useState<readonly FileFound[]>(), [file, setFile] = useState(''), [cell, setCell] = useState(''), [format, setFormat] = useState<(typeof numberFormats)[number]['value']>(''), [said, setSaid] = useState('')
  const find = (): void => { setSaid('Looking'); const report = (): void => { setSaid('We could not look for files now. Try again') }; search(view, query.trim()).then((list) => { setFound(list); setFile(list[0]?.id ?? ''); setSaid(list.length === 0 ? 'No spreadsheet fits' : '') }, report) }
  const leave = (): void => { view.openDialog(undefined) }, wanted = cell.trim(), go = (): void => { leave(); view.edit([linkTo(here.block, file, wanted, { from: here.from, to: here.to }, format === '' ? undefined : format)], 'Link to a spreadsheet') }
  return <Question title="Put in a number from a spreadsheet" onLeave={leave} buttons={<><Press says="Cancel" look="plain" onPress={leave} /><Press says="Link" look="main" off={file === '' || wanted === ''} onPress={go} /></>}>
    <div className="ao-stack">
      <div className="ao-row ao-find-file" onKeyDown={(event) => { if (event.key === 'Enter') { event.preventDefault(); find() } }}><Entry says="Find a spreadsheet" value={query} hint="Part of its name" onChange={setQuery} /><Press says="Find" look="plain" onPress={find} /></div>
      {found === undefined || found.length === 0 ? null : <Chosen says="Spreadsheet" value={file} options={found.map((f) => ({ value: f.id, says: f.title }))} onChoose={setFile} />}
      {said === '' ? null : <p className="ao-quiet" role="status">{said}</p>}
      <Entry says="Cell" value={cell} hint="Revenue!D6" onChange={setCell} /><Chosen says="How it looks" value={format} options={numberFormats} onChoose={setFormat} />
      <p className="ao-quiet">{here.words === '' ? 'The number comes where the caret is' : `The number takes the place of "${here.words.slice(0, 60)}"`}</p>
    </div>
  </Question>
}
