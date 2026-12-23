import { useState, type ReactNode } from 'react'
import { DropFiles, Entry, Press, Question, usePart } from '@office/draw/editor'
import { ChartDialog } from './chart-dialog.tsx'
import type { DialogName } from './deck-view.ts'
import { cancel, close } from './dialog-buttons.tsx'
import { FileLinkDialog } from './file-link-dialog.tsx'
import { linkTargetOf } from './link-target.ts'
import type { Open } from './panel-fields.tsx'
import { placeInMiddle } from './placing.ts'
import { citeSource, setHyperlink, setSlide } from './raw-edits.ts'

const whole = (text: string, most: number): number | undefined => {
  const n = Number(text)
  return Number.isInteger(n) && n >= 1 && n <= most ? n : undefined
}
function TableDialog({ view }: Open): ReactNode {
  const [rows, setRows] = useState('3'),
    [columns, setColumns] = useState('4'),
    high = whole(rows, 100),
    wide = whole(columns, 50)
  return (
    <Question
      title="Add a table"
      onLeave={() => {
        close(view)
      }}
      buttons={
        <>
          {cancel(view)}
          <Press
            says="Add"
            look="main"
            off={high === undefined || wide === undefined}
            onPress={() => {
              close(view)
              placeInMiddle(view, 'table', high, wide)
            }}
          />
        </>
      }
    >
      <div className="ao-pair">
        <Entry says="Rows" value={rows} onChange={setRows} />
        <Entry says="Columns" value={columns} onChange={setColumns} />
      </div>
    </Question>
  )
}
function WebLinkDialog({ view }: Open): ReactNode {
  const [target] = useState(() => linkTargetOf(view)),
    [to, setTo] = useState(target.to),
    wanted = to.trim(),
    slide = /^(?:slide\s*)?(\d+)$/i.exec(wanted)?.[1],
    address =
      slide === undefined
        ? /^[a-z][a-z\d+.-]*:/i.test(wanted)
          ? wanted
          : wanted.includes('@') && !wanted.includes('/')
            ? `mailto:${wanted}`
            : `https://${wanted}`
        : `Slide ${slide}`
  const set = (next: string | null, says: string): void => {
    close(view)
    view.edit([setHyperlink(target.at, next, target.how)], says)
  }
  return (
    <Question
      title={target.to === '' ? 'Add a link' : 'Change the link'}
      onLeave={() => {
        close(view)
      }}
      buttons={
        <>
          {cancel(view)}
          {target.to === '' ? null : (
            <Press
              says="Remove the link"
              look="plain"
              onPress={() => {
                set(null, 'Remove a link')
              }}
            />
          )}
          <Press
            says="Save"
            look="main"
            off={wanted === ''}
            onPress={() => {
              set(address, 'Add a link')
            }}
          />
        </>
      }
    >
      <Entry says="A web page, an email address or a slide" value={to} hint="example.com or Slide 4" onChange={setTo} />
      <p className="ao-quiet">
        {target.how.whole === true ? 'The whole shape leads there' : 'The words you chose lead there'}
      </p>
    </Question>
  )
}
function SectionDialog({ view }: Open): ReactNode {
  const [name, setName] = useState(''),
    go = (): void => {
      const { slide } = view.choice
      close(view)
      view.edit([setSlide(slide, { section: name.trim() })], 'Begin a section')
    }
  return (
    <Question
      title="Begin a section here"
      onLeave={() => {
        close(view)
      }}
      buttons={
        <>
          {cancel(view)}
          <Press says="Begin" look="main" off={name.trim() === ''} onPress={go} />
        </>
      }
    >
      <Entry says="Name" value={name} onChange={setName} />
    </Question>
  )
}
function PictureDialog({ view }: Open): ReactNode {
  const instead = usePart(
      view.followers,
      'state',
      () => view.look.shapes.length === 1 && view.look.shapes[0]?.kind === 'picture',
    ),
    take = (files: readonly File[]): void => {
      const [first] = files
      close(view)
      if (first === undefined) return
      if (instead) view.putInstead(first)
      else view.putFiles(files)
    }
  return (
    <Question
      title={instead ? 'Replace the picture' : 'Add a picture'}
      onLeave={() => {
        close(view)
      }}
      buttons={cancel(view)}
    >
      <DropFiles says="Choose a picture" accept="image/*" many={!instead} onFiles={take} />
      <p className="ao-quiet">You can also drop pictures on the slide, or paste them</p>
    </Question>
  )
}
function SourceDialog({ view }: Open): ReactNode {
  const one = usePart(view.followers, 'state', () => view.look.shapes.length === 1),
    [web, setWeb] = useState(''),
    [quote, setQuote] = useState(''),
    [note, setNote] = useState(''),
    address = web.trim() === '' ? undefined : /^https?:\/\//i.test(web.trim()) ? web.trim() : `https://${web.trim()}`,
    empty = address === undefined && note.trim() === ''
  const source = {
    ...(address === undefined ? {} : { web: address }),
    ...(quote.trim() === '' ? {} : { quote: quote.trim() }),
    ...(note.trim() === '' ? {} : { note: note.trim() }),
  }
  const go = (): void => {
    const [at] = view.addresses
    close(view)
    if (at !== undefined && view.edit([citeSource(at, source)], 'Add a source') && view.panel !== 'sources')
      view.openPanel('sources')
  }
  return (
    <Question
      title="Where does this come from?"
      onLeave={() => {
        close(view)
      }}
      buttons={
        <>
          {cancel(view)}
          <Press says="Save" look="main" off={empty || !one} onPress={go} />
        </>
      }
    >
      <div className="ao-stack">
        <Entry says="Web page" value={web} hint="example.com/report" onChange={setWeb} />
        <Entry says="What it says there" value={quote} hint="The words or the number" onChange={setQuote} />
        <Entry says="Or why this is so" value={note} hint="When there is nothing to show" onChange={setNote} />
      </div>
    </Question>
  )
}
function Dialog({ view, name }: Open & { readonly name: DialogName }): ReactNode {
  switch (name) {
    case 'table':
      return <TableDialog view={view} />
    case 'chart':
      return <ChartDialog view={view} />
    case 'webLink':
      return <WebLinkDialog view={view} />
    case 'fileLink':
      return <FileLinkDialog view={view} />
    case 'section':
      return <SectionDialog view={view} />
    case 'picture':
      return <PictureDialog view={view} />
    case 'source':
      return <SourceDialog view={view} />
  }
}
export function Dialogs({ view }: Open): ReactNode {
  const name = usePart(view.followers, 'state', () => view.dialog)
  return name === undefined ? null : <Dialog key={name} view={view} name={name} />
}
