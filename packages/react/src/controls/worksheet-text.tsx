import type { DelimitedOutput } from '@office/core'
import { Press, Question } from '@office/draw/editor'
import { useState, type ReactNode } from 'react'

interface Options {
  readonly purpose: 'import' | 'download'
  readonly onLeave: () => void
  readonly chooseSettings: (format: 'csv' | 'tsv', settings: DelimitedOutput) => void
}

export function WorksheetText({ purpose, onLeave, chooseSettings }: Options): ReactNode {
  const [format, setFormat] = useState<'csv' | 'tsv'>('csv')
  const [encoding, setEncoding] = useState<DelimitedOutput['encoding']>('utf-8')
  const [locale, setLocale] = useState<DelimitedOutput['locale']>('en-US')
  const importing = purpose === 'import'
  const choose = () => {
    onLeave()
    chooseSettings(format, { encoding, locale })
  }
  return (
    <Question
      title={importing ? 'Import worksheet text' : 'Download worksheet values'}
      onLeave={onLeave}
      buttons={
        <>
          <Press says="Cancel" look="plain" onPress={onLeave} />
          <Press says={importing ? 'Choose text files' : 'Download values'} look="main" onPress={choose} />
        </>
      }
    >
      <p>
        {importing
          ? 'Each CSV or TSV file opens in its own workbook. Formula text stays literal.'
          : 'Only the current sheet’s values are included. Formulas, formatting and other sheets stay in the workbook.'}
      </p>
      <label>
        Separator
        <select
          className="ao-input"
          value={format}
          onChange={(event) => setFormat(event.currentTarget.value === 'tsv' ? 'tsv' : 'csv')}
        >
          <option value="csv">Comma (CSV)</option>
          <option value="tsv">Tab (TSV)</option>
        </select>
      </label>
      <label>
        Number format
        <select
          className="ao-input"
          value={locale}
          onChange={(event) => setLocale(event.currentTarget.value === 'de-DE' ? 'de-DE' : 'en-US')}
        >
          <option value="en-US">1,234.56 (English, US)</option>
          <option value="de-DE">1.234,56 (German, Germany)</option>
        </select>
      </label>
      <label>
        Text encoding
        <select
          className="ao-input"
          value={encoding}
          onChange={(event) => setEncoding(event.currentTarget.value === 'utf-16le' ? 'utf-16le' : 'utf-8')}
        >
          <option value="utf-8">UTF-8</option>
          <option value="utf-16le">UTF-16LE with byte order mark</option>
        </select>
      </label>
    </Question>
  )
}
