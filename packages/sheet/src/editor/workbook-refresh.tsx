import { useState, type ReactNode } from 'react'
import { Lifetime, Press, usePart, usePartOfFile, type SeenLink } from '@office/draw/editor'
import type { Open } from './panel-fields.tsx'
import { updateLinks } from './raw-edits.ts'

const linkedCell = (link: SeenLink) => link.kind === 'derived_from'
const pauseMessage = 'Automatic updates paused. Review the linked cells before starting again.'

function follow(view: Open['view'], paused: () => void): () => void {
  const life = new Lifetime()
  const selected = () => view.links.all.filter(linkedCell)
  const first = selected()
  const known = new Map(first.map((link) => [link.id, link]))
  let pending: ReadonlySet<string> | undefined
  const pause = (): void => {
    life.close()
    paused()
  }
  const check = (): void => {
    const target = view.host.view()
    if (!target.connected || !view.canEdit || !view.can('updateLinks') || target.lost.length > 0) return pause()
    if (target.waiting > 0 || target.unfinished > 0) return
    const links = selected()
    if (links.length === 0 || links.length > 500 || links.length !== known.size) return pause()
    const changed: string[] = []
    for (const link of links) {
      const was = known.get(link.id)
      if (
        !was ||
        was.artifact !== link.artifact ||
        was.at !== link.at ||
        was.address !== link.address ||
        link.state === 'gone' ||
        link.state === 'not_visible_to_you'
      )
        return pause()
      if (pending?.has(link.id)) {
        if (link.revision <= was.revision) return pause()
      } else if (link.revision !== was.revision || link.mark !== was.mark) return pause()
      if (link.state === 'changed') changed.push(link.id)
    }
    if (pending !== undefined) {
      pending = undefined
      for (const link of links) known.set(link.id, link)
    }
    if (changed.length === 0 || links.some((link) => link.state === 'not_checked_yet')) return
    pending = new Set(changed)
    if (
      view.request([updateLinks(changed)], 'Automatically update linked cells', { since: target.revision }) !==
      undefined
    )
      pause()
  }
  let scheduled = false
  const schedule = (): void => {
    if (scheduled) return
    scheduled = true
    life.after(0, () => {
      scheduled = false
      check()
    })
  }
  life.until(view.followers.follow('state', schedule))
  schedule()
  return life.close
}

export function AutomaticRefresh({ view }: Open): ReactNode {
  const [state, set] = useState<'off' | 'active' | 'paused'>('off')
  const [start] = useState(
    () => () =>
      follow(view, () => {
        set('paused')
      }),
  )
  const count = usePart(view.followers, 'state', () => view.links.all).filter(linkedCell).length
  const enabled = usePartOfFile(
    view.host,
    (target) => target.connected && view.canEdit && view.can('updateLinks') && target.lost.length === 0,
  )
  return (
    <div ref={state === 'active' ? start : undefined}>
      {state === 'active' ? (
        <Press
          says="Pause automatic updates"
          look="plain"
          onPress={() => {
            set('off')
          }}
        />
      ) : (
        <Press
          says="Update linked cells automatically"
          look="plain"
          off={!enabled || count > 500}
          onPress={() => {
            set('active')
          }}
        />
      )}
      <p className="ao-quiet">
        {count > 500
          ? 'Update up to 500 linked cells automatically. Use manual updates for more.'
          : 'Follow saved changes while this panel is open. Undo pauses automatic updates.'}
      </p>
      {state === 'paused' ? <p role="status">{pauseMessage}</p> : null}
    </div>
  )
}
