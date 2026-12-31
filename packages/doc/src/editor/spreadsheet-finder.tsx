import { useState, type ReactNode } from 'react'
import { Effect, Schema } from 'effect'
import { Press } from '@office/draw/editor'
import { asked, beginWith, type Asked } from '@office/draw/editor/effect'
import type { DocView } from './doc-view.ts'
import { Chosen, Entry, type Open } from './panel-fields.tsx'

const Found = Schema.Struct({
  results: Schema.Array(Schema.Struct({ id: Schema.String, type: Schema.String, title: Schema.String })),
})
interface FileFound {
  readonly id: string
  readonly title: string
}
function search(view: DocView, query: string): Asked<readonly FileFound[]> {
  return Effect.gen(function* () {
    const { results } = yield* asked(() =>
        view.host.ask('search', { ...(query === '' ? {} : { query }), type: 'spreadsheet' }, Found),
      ),
      titles = new Map(results.filter((r) => r.type === 'spreadsheet').map((r) => [r.id, r.title]))
    return [...titles].map(([id, title]) => ({ id, title }))
  })
}
export function SpreadsheetFinder({
  view,
  file,
  onFile,
}: Open & { readonly file: string; readonly onFile: (id: string) => void }): ReactNode {
  const [query, setQuery] = useState(''),
    [found, setFound] = useState<readonly FileFound[]>(),
    [said, setSaid] = useState('')
  const find = (): void => {
    setSaid('Looking')
    const report = (): void => {
      setSaid('We could not look for files now. Try again')
    }
    beginWith(
      search(view, query.trim()),
      (list) => {
        setFound(list)
        onFile(list[0]?.id ?? '')
        setSaid(list.length === 0 ? 'No spreadsheet fits' : '')
      },
      report,
    )
  }
  return (
    <>
      <div
        className="ao-row ao-find-file"
        onKeyDown={(event) => {
          if (event.key === 'Enter') {
            event.preventDefault()
            find()
          }
        }}
      >
        <Entry says="Find a spreadsheet" value={query} hint="Part of its name" onChange={setQuery} />
        <Press says="Find" look="plain" onPress={find} />
      </div>
      {found === undefined || found.length === 0 ? null : (
        <Chosen
          says="Spreadsheet"
          value={file}
          options={found.map((f) => ({ value: f.id, says: f.title }))}
          onChoose={onFile}
        />
      )}
      {said === '' ? null : (
        <p className="ao-quiet" role="status">
          {said}
        </p>
      )}
    </>
  )
}
