import { Result } from 'effect'
import { readAs } from '@office/core'
import type { FileHost } from '@office/core'
import { useRead } from '@office/draw/editor'
import { useState, type ReactNode } from 'react'
import { SetPdfLink } from '../model/link-regions.ts'
import type { PdfDocument } from '../model/pdf-document.ts'

type Region = SetPdfLink['region']
interface Selection {
  readonly id: string
  readonly pdf: {
    readonly link: {
      readonly target?: number | undefined
      readonly name?: string | undefined
      readonly url?: string | undefined
      readonly region: Region
    }
  }
}
interface Props {
  readonly host: FileHost<PdfDocument>
  readonly page: number
  readonly current: Selection | undefined
  readonly close: () => void
}
export function LinkRegion({ host, page, current, close }: Props): ReactNode {
  const item = current?.pdf.link
  const [kind, choose] = useState(item?.url !== undefined ? 'web' : item?.name !== undefined ? 'named' : 'page')
  const [name, rename] = useState(item?.name ?? '')
  const [address, enter] = useState(item?.url ?? '')
  const [target, go] = useState(String(item?.target ?? page))
  const [region, set] = useState<Region>(item?.region ?? { left: 20, bottom: 30, right: 50, top: 60 })
  const [error, report] = useState<string>()
  const { revision, count, ready } = useRead(host, (v) => ({
    revision: v.revision,
    count: v.reader.count,
    ready: v.connected && v.waiting === 0,
  }))
  const save = () => {
    const destination =
      kind === 'web'
        ? { kind, url: address }
        : kind === 'named'
          ? { kind, name, ...(target === '' ? {} : { page: Number(target) }) }
          : { kind, page: Number(target) }
    const input = readAs(SetPdfLink, {
      revision,
      page,
      region,
      destination,
      ...(current === undefined ? {} : { id: current.id }),
    })
    if (Result.isFailure(input)) {
      report('Check the link region, destination page, simple name or HTTP address without credentials.')
      return
    }
    const problem = host.edit([{ edit: 'setPdfLink', ...input.success }], 'Edit PDF link region', revision)
    if (problem === undefined) close()
    else report(problem.refusal.message)
  }
  return (
    <form
      aria-label="PDF link region"
      onSubmit={(event) => {
        event.preventDefault()
        save()
      }}
    >
      <label>
        Link type{' '}
        <select value={kind} onChange={(event) => choose(event.currentTarget.value)}>
          <option value="page">Page</option>
          <option value="named">Named destination</option>
          <option value="web">Web address</option>
        </select>
      </label>
      {kind === 'named' ? (
        <label>
          Destination name{' '}
          <input
            required
            maxLength={64}
            type="text"
            value={name}
            onChange={(event) => rename(event.currentTarget.value)}
          />
        </label>
      ) : null}
      {kind === 'web' ? (
        <label>
          Web address{' '}
          <input
            required
            maxLength={2000}
            type="text"
            value={address}
            onChange={(event) => enter(event.currentTarget.value)}
          />
        </label>
      ) : (
        <label>
          Destination page{' '}
          <input
            type="number"
            min={1}
            max={count}
            required={kind === 'page'}
            value={target}
            onChange={(event) => go(event.currentTarget.value)}
          />
        </label>
      )}
      {kind === 'named' ? (
        <small>Leave the page blank to reuse a name. Setting the page updates every link to that name.</small>
      ) : null}
      <fieldset>
        <legend>Region in PDF coordinates</legend>
        {(['left', 'bottom', 'right', 'top'] as const).map((field) => (
          <label key={field}>
            {field}{' '}
            <input
              type="number"
              min={-1000000}
              max={1000000}
              required
              value={region[field]}
              onChange={(event) => set({ ...region, [field]: Number(event.currentTarget.value) })}
            />
          </label>
        ))}
      </fieldset>
      <button type="submit" disabled={!ready}>
        Save link region
      </button>
      <button type="button" onClick={close}>
        Cancel
      </button>
      {error === undefined ? null : <span role="alert">{error}</span>}
    </form>
  )
}
