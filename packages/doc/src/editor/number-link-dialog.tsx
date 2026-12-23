import { useState, type ReactNode } from 'react'
import { Press, Question } from '@office/draw/editor'
import { behindLink, insertHere } from './caret-behind.ts'
import { wordsHere } from './link-target.ts'
import { numberFormats } from './names.data.ts'
import { Chosen, Entry, type Open } from './panel-fields.tsx'
import { linkTo } from './raw-edits.ts'
import { SpreadsheetFinder } from './spreadsheet-finder.tsx'

export function NumberLinkDialog({ view }: Open): ReactNode {
  const [here] = useState(() => wordsHere(view, false)),
    [file, setFile] = useState(''),
    [cell, setCell] = useState(''),
    [format, setFormat] = useState<(typeof numberFormats)[number]['value']>(''),
    [waits, setWaits] = useState(false)
  const leave = (): void => {
      view.openDialog(undefined)
    },
    wanted = cell.trim(),
    go = (): void => {
      setWaits(true)
      if (
        !insertHere(
          view,
          [linkTo(here.block, file, wanted, { from: here.from, to: here.to }, format === '' ? undefined : format)],
          'Link to a spreadsheet',
          behindLink(view, here.block, file),
          leave,
        )
      )
        leave()
    }
  return (
    <Question
      title="Put in a number from a spreadsheet"
      onLeave={leave}
      stays={waits}
      buttons={
        <>
          <Press says="Cancel" look="plain" off={waits} onPress={leave} />
          <Press says="Link" look="main" off={waits || file === '' || wanted === ''} onPress={go} />
        </>
      }
    >
      <div className="ao-stack">
        <SpreadsheetFinder view={view} file={file} onFile={setFile} />
        <Entry says="Cell" value={cell} hint="Revenue!D6" onChange={setCell} />
        <Chosen says="How it looks" value={format} options={numberFormats} onChoose={setFormat} />
        <p className="ao-quiet">
          {here.words === ''
            ? 'The number comes where the caret is'
            : `The number takes the place of "${here.words.slice(0, 60)}"`}
        </p>
      </div>
    </Question>
  )
}
