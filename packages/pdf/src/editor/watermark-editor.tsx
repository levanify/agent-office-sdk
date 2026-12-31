import { Result } from 'effect'
import { readAs } from '@office/core'
import type { FileHost } from '@office/core'
import { useState, type ReactNode } from 'react'
import type { PageEntry } from '../model/page-arrangement.ts'
import type { PdfDocument } from '../model/pdf-document.ts'
import { WatermarkInput, type VisibleStamp } from '../model/watermark.ts'
import { readPages } from './arrange-pages.tsx'

interface Props {
  readonly host: FileHost<PdfDocument>
  readonly place: string
  readonly ready: boolean
  readonly revision: number
}
interface Item extends PageEntry {
  readonly pictures?: readonly string[] | undefined
}
type Options = Props & { readonly pages: readonly Item[]; readonly close: () => void }

function EditMark({
  host,
  revision,
  ready,
  pages,
  close,
  layer,
}: { readonly layer: VisibleStamp['layer'] } & Options): ReactNode {
  const selected = pages.filter((p) => p.watermarks?.some((mark) => mark.layer === layer))
  const old = selected[0]?.watermarks?.find((mark) => mark.layer === layer)
  const [text, write] = useState(old !== undefined && 'text' in old.asset ? old.asset.text : 'DRAFT')
  const [image, picture] = useState(old !== undefined && 'image' in old.asset ? old.asset.image : '')
  const [opacity, fade] = useState(String(old?.opacity ?? 0.2))
  const [all, every] = useState(old?.all ?? true)
  const [chosen, select] = useState(() => new Set(selected.map((p) => p.id)))
  const [error, report] = useState<string>()
  const count = all ? pages.length : chosen.size
  const submit = (remove: boolean) => {
    const asset = image === '' ? { text } : { image }
    const parsed = readAs(WatermarkInput, {
      pages: remove || all ? 'all' : [...chosen],
      layer,
      asset: remove ? null : asset,
      opacity: remove ? 1 : Number(opacity),
    })
    if (Result.isFailure(parsed)) {
      report('Choose a mark, opacity and up to 1,000 specific pages or all pages.')
      return
    }
    const reason = host.edit(
      [{ edit: 'watermark', ...parsed.success }],
      remove ? 'Remove PDF watermark' : 'Update PDF watermark',
      revision,
    )
    if (reason === undefined) close()
    else report(reason.refusal.message)
  }
  return (
    <form
      onSubmit={(e) => {
        e.preventDefault()
        submit(false)
      }}
    >
      <label>
        Mark source{' '}
        <select value={image} onChange={(e) => picture(e.currentTarget.value)}>
          <option value="">Text</option>
          {pages.flatMap((p) =>
            (p.pictures ?? []).map((id) => (
              <option key={id} value={id}>
                Page {p.page} · {id}
              </option>
            )),
          )}
        </select>
      </label>
      {image === '' ? (
        <label>
          Mark text <input value={text} required maxLength={64} onChange={(e) => write(e.currentTarget.value)} />
        </label>
      ) : (
        <p>Uses the entire original picture, including cropped areas.</p>
      )}
      <label>
        Mark opacity{' '}
        <input
          type="number"
          required
          min={0.01}
          max={1}
          step="any"
          value={opacity}
          onChange={(e) => fade(e.currentTarget.value)}
        />
      </label>
      <label>
        <input type="checkbox" checked={all} onChange={(e) => every(e.currentTarget.checked)} /> All pages including new
        pages
      </label>
      {all ? null : (
        <label>
          Pages to mark{' '}
          <select
            multiple
            value={[...chosen]}
            onChange={(e) => select(new Set(Array.from(e.currentTarget.selectedOptions, (o) => o.value)))}
          >
            {pages.map((p) => (
              <option key={p.id} value={p.id}>
                Page {p.page}
              </option>
            ))}
          </select>
        </label>
      )}
      <p>
        {(image === '' ? text : image) +
          ' · ' +
          Math.round(Number(opacity) * 100) +
          '% · ' +
          count +
          (count === 1 ? ' page' : ' pages')}
      </p>
      <button type="submit" disabled={!ready || count === 0}>
        Apply watermark
      </button>
      {old === undefined ? null : (
        <button type="button" disabled={!ready} onClick={() => submit(true)}>
          Remove watermark
        </button>
      )}
      {error === undefined ? null : <span role="alert">{error}</span>}
    </form>
  )
}
function Marks(props: Options): ReactNode {
  const [layer, choose] = useState<VisibleStamp['layer']>('background')
  return (
    <section aria-label="PDF watermark">
      <label>
        Watermark layer{' '}
        <select
          value={layer}
          onChange={(e) => choose(e.currentTarget.value === 'foreground' ? 'foreground' : 'background')}
        >
          <option value="background">Background</option>
          <option value="foreground">Foreground</option>
        </select>
      </label>
      <EditMark {...props} key={layer} layer={layer} />
    </section>
  )
}
export function WatermarkEditor(props: Props): ReactNode {
  const [pages, list] = useState<readonly Item[]>()
  const [busy, load] = useState(false)
  const [error, report] = useState<string>()
  const toggle = async () => {
    if (pages !== undefined) {
      list(undefined)
      return
    }
    load(true)
    report(undefined)
    try {
      list(await readPages(props))
    } catch (reason) {
      report(reason instanceof Error ? reason.message : 'Cannot read these pages.')
    } finally {
      load(false)
    }
  }
  return (
    <>
      <button
        type="button"
        aria-expanded={pages !== undefined}
        disabled={!props.ready || busy}
        onClick={() => {
          void toggle()
        }}
      >
        Watermarks
      </button>
      {pages === undefined ? null : <Marks {...props} pages={pages} close={() => list(undefined)} />}
      {error === undefined ? null : <span role="alert">{error}</span>}
    </>
  )
}
