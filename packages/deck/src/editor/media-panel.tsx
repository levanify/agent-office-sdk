import { useState, type ReactNode } from 'react'
import { Chosen, Entry, Part, Press, usePart } from '@office/draw/editor'
import { timelineOn } from '../model/builds.ts'
import { mediaTrack, validClip, type Clip } from '../model/media.ts'
import { shapesOn } from '../model/shapes.ts'
import { waveDuration } from '../model/wave.ts'
import type { Open } from './panel-fields.tsx'
import { setMedia } from './raw-edits.ts'
import type { DeckView } from './deck-view.ts'

async function add(view: DeckView, slide: string, file: File): Promise<void> {
  if (file.size > 50 * 1024 * 1024) {
    view.say('Choose a WAV file of up to 50 MB')
    return
  }
  const bytes = new Uint8Array(await file.arrayBuffer())
  if (waveDuration(bytes) === undefined) {
    view.say('Choose a mono or stereo PCM WAV file with 8 or 16 bit samples')
    return
  }
  const upload = await view.host.sendFile({ name: file.name, size: bytes.length, bytes: () => Promise.resolve(bytes) })
  insertAudio(view, slide, file.name, upload)
}
function insertAudio(view: DeckView, slide: string, fileName: string, upload: string): void {
  if (view.canEdit && view.can('setMedia') && view.choice.slide === slide) {
    const name = fileName
      .replace(/\.wav$/i, '')
      .trim()
      .slice(0, 200)
    view.editNew([setMedia(slide, { upload, ...(name === '' ? {} : { name }) })], 'Add audio')
  }
}
export function MediaPanel({ view }: Open): ReactNode {
  const look = usePart(view.followers, 'state', () => view.look)
  const [selection, choose] = useState('')
  const [sending, setSending] = useState(false)
  const slide = view.entry
  if (!look.canEdit || !view.can('setMedia') || slide === undefined || look.chosenSlides !== 1) return null
  const tree = view.deck.tree(slide.path),
    timeline = timelineOn(tree)
  if (timeline === undefined) return null
  const tracks = shapesOn(tree).flatMap((shape) => {
    const track = shape.hidden ? undefined : mediaTrack(view.deck, shape.element, timeline.media)
    return track === undefined || track.clip.kind !== 'audio'
      ? []
      : [{ value: String(shape.id), says: shape.name, clip: track.clip }]
  })
  const current =
    tracks.find((t) => t.value === selection) ?? tracks.find((t) => t.value === look.shapes[0]?.id) ?? tracks[0]
  return (
    <Part title="Slide audio">
      <label className="ao-press ao-choose-file" data-look="plain">
        Add audio
        <input
          type="file"
          accept=".wav,audio/wav,audio/x-wav"
          disabled={sending}
          onChange={(event) => {
            const [file] = event.currentTarget.files ?? []
            event.currentTarget.value = ''
            if (file === undefined) return
            setSending(true)
            choose('')
            const report = () => {
              view.say('The audio upload failed. Try again')
            }
            add(view, slide.id, file)
              .catch(report)
              .finally(() => {
                setSending(false)
              })
          }}
        />
      </label>
      <p>
        {sending ? 'Uploading audio…' : 'PCM WAV up to 50 MB. Trimming keeps the original audio in the editable file.'}
      </p>
      {current === undefined ? null : (
        <>
          <Chosen says="Audio clip" value={current.value} options={tracks} onChoose={choose} />
          <ClipEditor key={JSON.stringify(current)} view={view} id={current.value} initialClip={current.clip} />
        </>
      )}
    </Part>
  )
}
function ClipEditor({ view, id, initialClip }: Open & { readonly id: string; readonly initialClip: Clip }): ReactNode {
  const [playback, setPlayback] = useState(initialClip.playback)
  const [start, setStart] = useState(String(initialClip.startMs)),
    [end, setEnd] = useState(String(initialClip.endMs))
  const [fadeIn, setFadeIn] = useState(String(initialClip.fadeInMs)),
    [fadeOut, setFadeOut] = useState(String(initialClip.fadeOutMs))
  const [bookmarks, setBookmarks] = useState(initialClip.bookmarks)
  const [name, setName] = useState(''),
    [time, setTime] = useState('')
  const ms = (value: string) => (value.trim() === '' ? NaN : Number(value))
  const options = {
    playback,
    startMs: ms(start),
    endMs: ms(end),
    fadeInMs: ms(fadeIn),
    fadeOutMs: ms(fadeOut),
    bookmarks,
  }
  const valid = validClip({ ...initialClip, ...options })
  const appended = [...bookmarks, { name: name.trim(), atMs: ms(time) }].sort((a, b) => a.atMs - b.atMs)
  return (
    <>
      <p>Original duration {initialClip.durationMs} ms</p>
      <label className="ao-field">
        Audio playback
        <select
          aria-label="Audio playback"
          className="ao-choice ao-boxed"
          value={playback}
          onChange={(event) => {
            setPlayback(event.currentTarget.value === 'automatic' ? 'automatic' : 'click')
          }}
        >
          <option value="click">On click</option>
          <option value="automatic">On slide entry</option>
        </select>
      </label>
      <Entry says="Start in milliseconds" kind="number" value={start} onChange={setStart} />
      <Entry says="End in milliseconds" kind="number" value={end} onChange={setEnd} />
      <Entry says="Fade in milliseconds" kind="number" value={fadeIn} onChange={setFadeIn} />
      <Entry says="Fade out milliseconds" kind="number" value={fadeOut} onChange={setFadeOut} />
      {bookmarks.map((b) => (
        <div key={b.name}>
          <span>
            {b.name} · {b.atMs} ms
          </span>
          <Press
            says={'Remove bookmark ' + b.name}
            onPress={() => {
              setBookmarks(bookmarks.filter((item) => item !== b))
            }}
          />
        </div>
      ))}
      <Entry says="Bookmark name" value={name} onChange={setName} />
      <Entry says="Bookmark in milliseconds" kind="number" value={time} onChange={setTime} />
      <Press
        says="Add bookmark"
        off={!validClip({ ...initialClip, ...options, bookmarks: appended })}
        onPress={() => {
          setBookmarks(appended)
          setTime('')
          setName('')
        }}
      />
      {valid ? null : (
        <p>Keep the range inside the recording, both fades inside the clip and all bookmarks before its end.</p>
      )}
      <Press
        says="Save audio"
        off={!valid}
        onPress={() => {
          view.edit([setMedia(view.addressOf(id), options)], 'Edit audio playback')
        }}
      />
    </>
  )
}
