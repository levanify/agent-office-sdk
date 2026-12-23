import { useState, type ReactNode } from 'react'
import { narration, Part, Press, type Recording } from '@office/draw/editor'
import { freeName } from '../model/shape-tree.ts'
import type { Open } from './panel-fields.tsx'
import { setMedia } from './raw-edits.ts'
export function NarrationPanel({ view, slide }: Open & { readonly slide: string }): ReactNode {
  const [take, show] = useState<Recording>({ step: 'idle' })
  const [consent, allow] = useState(false)
  const [camera, pickCamera] = useState(false)
  const [session] = useState(() => narration(show))
  const save = (file: File): void => {
    show({ step: 'attaching' })
    const send = (source: File) =>
      view.host.sendFile({
        name: source.name,
        size: source.size,
        bytes: async () => new Uint8Array(await source.arrayBuffer()),
      })
    const apply = (upload: string, poster: string | undefined): void => {
      const entry = view.entry
      if (entry?.id !== slide || !view.canEdit || !view.can('setMedia')) return
      const name = freeName(view.deck.tree(entry.path), 'Narration')
      view.editNew(
        [setMedia(slide, { upload, name, playback: 'automatic', ...(poster === undefined ? {} : { poster }) })],
        'Attach narration',
      )
    }
    const report = () => {
      view.say('Could not upload the narration. Try again.')
      show(take)
    }
    session.attach(file, send, apply).catch(report)
  }
  return (
    <Part title="Narration">
      <div ref={session.mount}>
        {take.step === 'idle' || take.step === 'unavailable' ? (
          <>
            {take.step === 'unavailable' ? (
              <p role="alert">Recording unavailable. Check device access and try again.</p>
            ) : null}
            <p>
              Record up to five minutes for this slide. Review before attaching. Leaving this slide discards unsaved
              recordings.
            </p>
            <label>
              <input
                type="checkbox"
                checked={consent}
                onChange={(event) => {
                  if (event.isTrusted) allow(event.currentTarget.checked)
                }}
              />
              Allow microphone for this recording
            </label>
            <label>
              <input
                type="checkbox"
                checked={camera}
                onChange={(event) => {
                  if (event.isTrusted) pickCamera(event.currentTarget.checked)
                }}
              />
              Include camera for this recording
            </label>
            <button
              type="button"
              className="ao-press"
              disabled={!consent}
              onClick={(event) => {
                if (!event.isTrusted || !consent || !view.canEdit || !view.can('setMedia') || view.entry?.id !== slide)
                  return
                allow(false)
                pickCamera(false)
                session.start(camera)
              }}
            >
              Start recording
            </button>
          </>
        ) : (
          <>
            {take.step === 'requesting' ? <p>Waiting for device access</p> : null}
            {take.step === 'recording' ? (
              <>
                <p role="status">
                  Recording {Math.floor(take.seconds / 60)}:{String(take.seconds % 60).padStart(2, '0')}
                </p>
                <Press says="Stop recording" onPress={session.stop} />
              </>
            ) : null}
            {take.step === 'preparing' ? <p>Preparing the local preview</p> : null}
            {take.step === 'review' ? (
              <>
                {take.file.type === 'video/mp4' ? (
                  <video controls playsInline src={take.url} aria-label="Camera preview" style={{ width: '100%' }} />
                ) : (
                  <audio controls src={take.url} aria-label="Narration preview" style={{ width: '100%' }} />
                )}
                <p>Attaching uploads this recording to the deck. It will play on slide entry.</p>
                <Press says="Attach narration" onPress={() => save(take.file)} />
              </>
            ) : null}
            {take.step === 'attaching' ? (
              <p>Attaching narration</p>
            ) : (
              <Press says="Discard recording" onPress={session.discard} />
            )}
          </>
        )}
      </div>
    </Part>
  )
}
