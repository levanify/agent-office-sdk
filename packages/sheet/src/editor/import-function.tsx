import { actions, isRefusal } from '@office/core'
import { Chosen, Part, Press, Tick, useRead } from '@office/draw/editor'
import { asked, beginWith } from '@office/draw/editor/effect'
import { useState, type ReactNode } from 'react'
import { findName } from '../changing/name-rules.ts'
import { mappedFunction, type PortableFunction } from '../read/named-functions.ts'
import { ChooseFile } from './choose-file.tsx'
import { useEditAsOpened, type Open } from './panel-fields.tsx'
import { setName } from './raw-edits.ts'

type Importing = Open & { readonly onDone: () => void }
export function ImportFunction({ view, onDone }: Importing): ReactNode {
  const [file, choose] = useState('')
  return (
    <Part title="Import a workbook function">
      <ChooseFile view={view} value={file} onChoose={choose} />
      {file === '' ? null : file === view.host.view().id ? (
        <p>Choose another spreadsheet.</p>
      ) : (
        <FunctionPage key={file} file={file} view={view} onDone={onDone} />
      )}
      <Press says="Cancel" onPress={onDone} look="plain" />
    </Part>
  )
}

interface Library {
  readonly items: readonly PortableFunction[]
  readonly next: string | undefined
  readonly revision: number
}
function FunctionPage({ view, file, onDone }: Importing & { readonly file: string }): ReactNode {
  const [library, show] = useState<Library>(),
    [busy, wait] = useState(false),
    [problem, report] = useState(''),
    [index, choose] = useState('0')
  const load = (after?: string): void => {
    wait(true)
    report('')
    const place = { id: file, what: 'outline', limit: 50, ...(after === undefined ? {} : { after }) }
    beginWith(
      asked(() => view.host.ask('fetch', place, actions.fetch.reply)),
      (result) => {
        wait(false)
        if (
          result.type !== 'spreadsheet' ||
          result.outline === undefined ||
          (after !== undefined && library?.revision !== result.revision)
        ) {
          show(undefined)
          report('The source changed. Load its functions again.')
          return
        }
        choose('0')
        show({
          items: result.outline.flatMap((row) => row.namedFunction ?? []),
          revision: result.revision,
          next: result.next,
        })
      },
      () => {
        wait(false)
        show(undefined)
        report('Could not read the source. Check access and try again.')
      },
    )
  }
  const current = library?.items[Number(index)]
  return (
    <>
      <div className="ao-panel-buttons">
        <Press
          says="Load functions"
          look="plain"
          off={busy}
          onPress={() => {
            load()
          }}
        />
        {library?.next === undefined ? null : (
          <Press
            says="Next page"
            look="plain"
            off={busy}
            onPress={() => {
              load(library.next)
            }}
          />
        )}
      </div>
      {problem === '' ? null : <p role="alert">{problem}</p>}
      {busy ? (
        <p role="status">Reading functions</p>
      ) : library === undefined ? null : current === undefined ? (
        <p>No standalone functions on this page.</p>
      ) : (
        <>
          <Chosen
            says="Source function"
            value={index}
            onChoose={choose}
            options={library.items.map((item, i) => ({
              value: String(i),
              says:
                (item.sheet !== undefined ? item.sheet + ' · ' : '') +
                item.name +
                '(' +
                item.parameters.join(', ') +
                ')',
            }))}
          />
          <Destination key={index} item={current} view={view} onDone={onDone} />
        </>
      )}
    </>
  )
}

function Destination({ view, onDone, item }: Importing & { readonly item: PortableFunction }): ReactNode {
  const edit = useEditAsOpened(view)
  const [mapping, setMapping] = useState<Readonly<Record<string, string>>>({}),
    [replace, confirm] = useState(false)
  const from = [
    ...new Set([
      ...(item.sheet !== undefined ? [item.sheet] : []),
      ...item.parts.flatMap((p) => (typeof p === 'string' ? [] : [p.sheet])),
    ]),
  ]
  const destinations = useRead(view.host, ({ reader }) =>
    reader.sheets.filter((s) => s.visibility === 'visible').map((s) => s.name),
  )
  const sheets = Object.fromEntries(
    from.map((name) => [
      name,
      Object.hasOwn(mapping, name)
        ? (mapping[name] ?? '')
        : (destinations.find((n) => n.toLowerCase() === name.toLowerCase()) ?? ''),
    ]),
  )
  const proposed = useRead(view.host, ({ reader }) => mappedFunction(reader, item, { sheets }))
  const collision = useRead(view.host, ({ reader }) =>
    isRefusal(proposed)
      ? undefined
      : findName(reader, item.name, proposed.sheet === undefined ? undefined : reader.sheetNamed(proposed.sheet)?.id),
  )
  const save = (): void => {
    if (isRefusal(proposed) || (collision !== undefined && (!replace || collision.hidden))) return
    const { name, means, sheet } = proposed
    if (
      edit(
        [
          setName(name, means, {
            ...(sheet === undefined ? {} : { sheet }),
            onConflict: collision === undefined ? 'refuse' : 'replace',
          }),
        ],
        'Import ' + name,
      )
    )
      onDone()
  }
  return (
    <>
      {from.map((name) => (
        <Chosen
          key={name}
          says={'Map ' + name + ' to'}
          value={sheets[name] ?? ''}
          options={[{ value: '', says: 'Choose a sheet' }, ...destinations.map((value) => ({ value, says: value }))]}
          onChoose={(value) => {
            confirm(false)
            setMapping({ ...mapping, [name]: value })
          }}
        />
      ))}
      {isRefusal(proposed) ? (
        <p>{proposed.message}</p>
      ) : (
        <>
          <p className="ao-quiet">{proposed.sheet ?? 'Workbook'} · Independent copy</p>
          <p>{proposed.means}</p>
        </>
      )}
      {collision === undefined ? null : collision.hidden ? (
        <p>That name is reserved.</p>
      ) : (
        <Tick says={'Replace ' + item.name} on={replace} onTurn={confirm} />
      )}
      <Press
        says="Use function"
        look="main"
        off={isRefusal(proposed) || (collision !== undefined && (!replace || collision.hidden))}
        onPress={save}
      />
    </>
  )
}
