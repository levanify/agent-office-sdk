import { useState, type ReactNode } from 'react'
import { Press, useRead } from '@office/draw/editor'
import { markTitle } from '../model/marked-header.ts'
import type { Mark } from '../model/watermark.ts'
import { Amount, Part, type Open } from './panel-fields.tsx'
import { watermarkPicture } from './put-files.ts'
import { setHeaderFooter } from './raw-edits.ts'
interface Selection extends Open {
  readonly section: number
  readonly where: string
  readonly off: boolean
}
export function WatermarkPanel({ view, section, where, off }: Selection): ReactNode {
  const [text, setText] = useState(''),
    [percent, setPercent] = useState(25),
    [sending, setSending] = useState(false)
  const current = useRead(view.host, ({ reader }) => {
    const target = reader.sections[section - 1]
    return target === undefined ? '' : markTitle(reader, target).slice(2)
  })
  const disabled = off || sending || !view.can('setHeaderFooter')
  const apply = (watermark: Mark): void => {
    view.edit(
      [setHeaderFooter(where, 'header', 'all', { watermark })],
      watermark === null ? 'Remove watermark' : 'Apply watermark',
    )
  }
  const upload = (file: File): void => {
    setSending(true)
    const report = (): void => {
      view.say('We could not send that picture. Try it again')
    }
    watermarkPicture(view, file, percent / 100)
      .then((mark) => {
        if (mark !== undefined) apply(mark)
      }, report)
      .finally(() => {
        setSending(false)
      })
      .catch(report)
  }
  return (
    <Part title="Watermark">
      <p className="ao-quiet">{current === '' ? 'All pages in the selected sections' : current}</p>
      <label className="ao-field">
        Watermark text
        <input
          className="ao-input"
          type="text"
          maxLength={48}
          value={text}
          disabled={disabled}
          onChange={(event) => {
            setText(event.currentTarget.value)
          }}
        />
      </label>
      <Amount
        says="Watermark opacity"
        unit="%"
        value={percent}
        off={disabled}
        least={1}
        most={100}
        onDone={setPercent}
      />
      <div className="ao-sides">
        <Press
          says="Apply watermark"
          off={disabled || text.trim() === ''}
          onPress={() => {
            apply({ kind: 'text', text, opacity: percent / 100 })
          }}
        />
        <Press
          says="Remove watermark"
          look="plain"
          off={disabled || (current === '' && where !== 'all')}
          onPress={() => {
            apply(null)
          }}
        />
      </div>
      <label className="ao-field">
        Picture watermark
        <input
          type="file"
          accept="image/png,image/jpeg,image/gif"
          disabled={disabled}
          onChange={(event) => {
            const file = event.currentTarget.files?.[0]
            event.currentTarget.value = ''
            if (file !== undefined) upload(file)
          }}
        />
      </label>
    </Part>
  )
}
