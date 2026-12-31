import { Result } from 'effect'
import { behindParagraph, behindText, caretParagraph, insertHere, isStillThere } from './caret-behind.ts'
import { readAs, publication, type PublicationEntry } from '@office/core'
import type { DocReader } from '../model/doc.ts'
import { paragraphsIn } from '../model/flow.ts'
import { publicationInfo } from '../model/publication.ts'
import { useState, type ReactNode } from 'react'
import { Press, Question, useRead } from '@office/draw/editor'
import { close, cancel } from './dialog-buttons.tsx'
import { same, useCanEdit, useDocumentNow } from './answers-to-fields.ts'
import { Chosen, Entry, type Open } from './panel-fields.tsx'
import { addCaption, addReference, setBibliographySource } from './raw-edits.ts'
import { captionNear, captionTargets, referenceTargets, shownKinds } from './reference-targets.ts'
export function CaptionDialog({ view }: Open): ReactNode {
  const all = useRead(view.host, ({ reader }) => captionTargets(reader)),
    [near] = useState(() => captionNear(view)),
    [at, setAt] = useState(
      () => all.find((t) => t.at === near || t.block === near.split('/')[0])?.at ?? all[0]?.at ?? '',
    ),
    now = all.find((t) => t.at === at),
    [label, setLabel] = useState(''),
    [text, setText] = useState('')
  const go = (): void => {
    close(view)
    view.edit([addCaption(at, text.trim(), label.trim() === '' ? undefined : label.trim())], 'Add a caption')
  }
  return (
    <Question
      title="Add a caption"
      onLeave={() => {
        close(view)
      }}
      buttons={
        <>
          {cancel(view)}
          <Press says="Add" look="main" off={now === undefined || text.trim() === ''} onPress={go} />
        </>
      }
    >
      {all.length === 0 ? (
        <p>A caption belongs to a table or a picture, and there is none in the text yet</p>
      ) : (
        <div className="ao-stack">
          <Chosen says="For" value={at} options={all.map((t) => ({ value: t.at, says: t.says }))} onChoose={setAt} />
          <Entry says="What it says" value={text} onChange={setText} />
          <Entry says="Label" value={label} hint={now?.kind === 'table' ? 'Table' : 'Figure'} onChange={setLabel} />
          <p className="ao-quiet">It gets its number by itself</p>
        </div>
      )}
    </Question>
  )
}
function publicationList(doc: DocReader) {
  const counts = new Map<string, number>(),
    entries = new Map<string, PublicationEntry>(),
    duplicates = new Set<string>()
  for (const paragraph of paragraphsIn(doc.body.blocks)) {
    const contents = publicationInfo(paragraph)
    for (const key of contents.citations ?? []) counts.set(key, (counts.get(key) ?? 0) + 1)
    for (const entry of contents.publications ?? []) {
      if (entries.has(entry.key)) duplicates.add(entry.key)
      entries.set(entry.key, entry)
    }
  }
  return [...entries.values()].map((entry) => ({
    entry,
    count: counts.get(entry.key) ?? 0,
    duplicate: duplicates.has(entry.key),
  }))
}
export function PublicationDialog({ view }: Open): ReactNode {
  const [at] = useState(() => caretParagraph(view)),
    canEdit = useCanEdit(view),
    now = useDocumentNow(view, (doc) => ({ records: publicationList(doc), here: isStillThere(view, at) })),
    [seen, setSeen] = useState(now.records)
  const [choice, setChoice] = useState(''),
    [confirm, setConfirm] = useState(false)
  const [key, setKey] = useState(''),
    [author, setAuthor] = useState(''),
    [title, setTitle] = useState(''),
    [year, setYear] = useState(''),
    [url, setUrl] = useState('')
  const [style, setStyle] = useState<'author-year' | 'key'>('author-year'),
    [action, setAction] = useState<'cite' | 'update'>('cite')
  const select = (value: string): void => {
    const item = now.records.find((r) => r.entry.key === value)?.entry
    const record = item !== undefined && !('legacy' in item) ? item : undefined
    setSeen(now.records)
    setChoice(value)
    setKey(value)
    setAuthor(record?.author ?? '')
    setTitle(record?.title ?? '')
    setYear(record === undefined ? '' : String(record.year))
    setUrl(record?.url ?? '')
    setStyle(record?.style === 'key' ? 'key' : 'author-year')
    setAction(item === undefined ? 'cite' : 'update')
  }
  const recordIn = (records: typeof seen, of: string) => records.find((r) => r.entry.key === of),
    selected = recordIn(now.records, choice) ?? recordIn(seen, choice),
    entryIn = (records: typeof seen) => {
      const record = recordIn(records, key.trim())
      return [record?.entry, record?.duplicate]
    }
  const warning =
    !canEdit || !same(entryIn(seen), entryIn(now.records)) || (action === 'cite' && !now.here)
      ? 'The document changed. Reopen this dialog to review the current sources.'
      : selected?.duplicate === true
        ? 'This key has duplicate entries. Resolve them before changing the source.'
        : undefined
  const source = readAs(publication, {
    key: key.trim(),
    author,
    title,
    year: /^[1-9]\d{0,3}$/.test(year) ? Number(year) : undefined,
    style,
    ...(url.trim() === '' ? {} : { url: url.trim() }),
  })
  const go = (): void => {
    if (Result.isFailure(source) || warning !== undefined) return
    close(view)
    const says = 'Update references'
    if (action === 'update') view.edit([setBibliographySource(source.success)], says)
    else insertHere(view, [setBibliographySource({ ...source.success, citeAt: [at] })], says, behindParagraph(view, at))
  }
  const remove = (): void => {
    if (selected === undefined || warning !== undefined) return
    close(view)
    view.edit([setBibliographySource({ key: selected.entry.key, remove: true })], 'Remove publication and citations')
  }
  const leave = (): void => {
    close(view)
  }
  if (confirm && selected !== undefined)
    return (
      <Question
        title="Publication citation"
        onLeave={leave}
        buttons={
          <>
            <Press
              says="Keep source"
              look="plain"
              onPress={() => {
                setConfirm(false)
              }}
            />
            <Press says="Remove source and citations" look="main" off={warning !== undefined} onPress={remove} />
          </>
        }
      >
        <p>
          Remove {selected.entry.key} from References and delete {selected.count}{' '}
          {selected.count === 1 ? 'citation' : 'citations'} from the document?
        </p>
        {warning === undefined ? null : <p>{warning}</p>}
      </Question>
    )
  return (
    <Question
      title="Publication citation"
      onLeave={leave}
      buttons={
        <>
          {cancel(view)}
          {selected === undefined ? null : (
            <Press
              says="Remove source"
              look="plain"
              off={warning !== undefined}
              onPress={() => {
                setConfirm(true)
              }}
            />
          )}
          <Press
            says="Save citation"
            look="main"
            off={Result.isFailure(source) || warning !== undefined}
            onPress={go}
          />
        </>
      }
    >
      <div className="ao-stack">
        <Chosen
          says="Saved source"
          value={choice}
          options={[
            { value: '', says: 'New source' },
            ...[...now.records, ...(selected === undefined || now.records.includes(selected) ? [] : [selected])].map(
              ({ entry }) => ({
                value: entry.key,
                says: entry.key + ' · ' + ('legacy' in entry ? 'Enter details' : entry.title),
              }),
            ),
          ]}
          onChoose={select}
        />
        {warning === undefined ? null : <p>{warning}</p>}
        {selected !== undefined && 'legacy' in selected.entry ? (
          <p>Only the key is available. Enter complete details to update the source.</p>
        ) : null}
        <Chosen
          says="Where"
          value={action}
          options={[
            { value: 'cite', says: 'Cite at the end of this paragraph' },
            { value: 'update', says: 'Update existing citations only' },
          ]}
          onChoose={setAction}
        />
        {selected === undefined ? <Entry says="Source key" value={key} hint="report-2026" onChange={setKey} /> : null}
        <p className="ao-quiet">Saving updates all citations for this key and its entry in References.</p>
        <Entry says="Publication title" value={title} onChange={setTitle} />
        <div className="ao-pair">
          <Entry says="Author" value={author} onChange={setAuthor} />
          <Entry says="Year" value={year} onChange={setYear} />
        </div>
        <Entry says="Web address" value={url} hint="Optional" onChange={setUrl} />
        <Chosen
          says="Citation style"
          value={style}
          options={[
            { value: 'author-year', says: 'Author and year' },
            { value: 'key', says: 'Source key in brackets' },
          ]}
          onChoose={setStyle}
        />
      </div>
    </Question>
  )
}
export function ReferenceDialog({ view }: Open): ReactNode {
  const all = useRead(view.host, ({ reader }) => referenceTargets(reader)),
    [at, setAt] = useState(() => all[0]?.at ?? ''),
    target = all.find((t) => t.at === at),
    [show, setShow] = useState(''),
    kinds = shownKinds(target),
    shown = kinds.some((k) => k.value === show) ? show : (kinds[0]?.value ?? 'page')
  const go = (): void => {
    const { block, at: offset } = view.over.to
    close(view)
    insertHere(
      view,
      [addReference(block, offset, at, shown)],
      'Add a reference',
      behindText(view, { block, at: offset }),
    )
  }
  return (
    <Question
      title="Refer to another place"
      onLeave={() => {
        close(view)
      }}
      buttons={
        <>
          {cancel(view)}
          <Press says="Add" look="main" off={target === undefined} onPress={go} />
        </>
      }
    >
      {all.length === 0 ? (
        <p>There are no headings, captions, footnotes or bookmarks to refer to yet</p>
      ) : (
        <div className="ao-stack">
          <Chosen says="To" value={at} options={all.map((t) => ({ value: t.at, says: t.says }))} onChoose={setAt} />
          <Chosen says="Show" value={shown} options={kinds} onChoose={setShow} />
          <p className="ao-quiet">It changes by itself when numbers or pages change</p>
        </div>
      )}
    </Question>
  )
}
