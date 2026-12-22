import { useState, type ReactNode } from 'react'
import { Press, Question, useRead } from '@office/draw/editor'
import { close, cancel } from './dialog-buttons.tsx'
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
export function PublicationDialog({ view }: Open): ReactNode {
  const [key, setKey] = useState(''),
    [author, setAuthor] = useState(''),
    [title, setTitle] = useState(''),
    [year, setYear] = useState(''),
    [url, setUrl] = useState('')
  const [style, setStyle] = useState<'author-year' | 'key'>('author-year'),
    [action, setAction] = useState<'cite' | 'update'>('cite')
  const ready =
    /^[A-Za-z0-9_-]{1,40}$/.test(key.trim()) &&
    author.trim() !== '' &&
    title.trim() !== '' &&
    /^[1-9]\d{0,3}$/.test(year)
  const go = (): void => {
    const source = {
      key: key.trim(),
      author,
      title,
      year: Number(year),
      style,
      url: url.trim() === '' ? undefined : url.trim(),
      citeAt: action === 'cite' ? [view.over.to.block] : undefined,
    }
    close(view)
    view.edit([setBibliographySource(source)], 'Update references')
  }
  return (
    <Question
      title="Publication citation"
      onLeave={() => {
        close(view)
      }}
      buttons={
        <>
          {cancel(view)}
          <Press says="Save citation" look="main" off={!ready} onPress={go} />
        </>
      }
    >
      <div className="ao-stack">
        <Chosen
          says="Where"
          value={action}
          options={[
            { value: 'cite', says: 'Cite at the end of this paragraph' },
            { value: 'update', says: 'Update existing citations only' },
          ]}
          onChoose={setAction}
        />
        <Entry says="Source key" value={key} hint="report-2026" onChange={setKey} />
        <p className="ao-quiet">Reuse a key to update all its citations and its entry in References.</p>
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
    view.edit([addReference(block, offset, at, shown)], 'Add a reference')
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
