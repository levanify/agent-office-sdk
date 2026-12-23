import { NarrationPanel } from './narration-panel.tsx'
import { useState, type ReactNode } from 'react'
import { videoPoster, Chosen, Entry, Part, Press, usePart, useRead } from '@office/draw/editor'
import { timelineOn } from '../model/builds.ts'
import { mediaTrack, validClip, type Clip } from '../model/media.ts'
import { shapesOn } from '../model/shapes.ts'
import { movieInfo } from '../model/movie.ts'
import { waveDuration } from '../model/wave.ts'
import type { Open } from './panel-fields.tsx'
import { setMedia } from './raw-edits.ts'
import type { DeckView } from './deck-view.ts'

async function add(view: DeckView, slide: string, file: File, kind: Clip['kind'], posterFile?: File): Promise<void> {
  if (file.size > 50 * 1024 * 1024 || (posterFile !== undefined && posterFile.size > 50 * 1024 * 1024)) {
    view.say('Choose media and poster files of up to 50 MB each')
    return
  }
  const bytes = new Uint8Array(await file.arrayBuffer())
  if (kind === 'audio' && waveDuration(bytes) === undefined) {
    view.say('Choose a mono or stereo PCM WAV file with 8 or 16 bit samples')
    return
  }
  if (kind === 'video' && movieInfo(bytes) === undefined) {
    view.say('Choose a local H.264 MP4 movie')
    return
  }
  const send = (name: string, data: Uint8Array) =>
    view.host.sendFile({ name, size: data.length, bytes: () => Promise.resolve(data) })
  const cover =
    kind === 'audio'
      ? undefined
      : posterFile === undefined
        ? await videoPoster(file)
        : new Uint8Array(await posterFile.arrayBuffer())
  const poster = cover === undefined ? undefined : await send(posterFile?.name ?? 'Frame.png', cover)
  const upload = await send(file.name, bytes)
  insertMedia(view, slide, file.name, upload, poster)
}
function insertMedia(
  view: DeckView,
  slide: string,
  fileName: string,
  upload: string,
  poster: string | undefined,
): void {
  if (view.canEdit && view.can('setMedia') && view.choice.slide === slide) {
    const name = fileName
      .replace(/\.(?:wav|mp4)$/i, '')
      .trim()
      .slice(0, 200)
    view.editNew(
      [setMedia(slide, { upload, ...(name === '' ? {} : { name }), ...(poster === undefined ? {} : { poster }) })],
      poster === undefined ? 'Add audio' : 'Add video',
    )
  }
}
export function MediaPanel({ view }: Open): ReactNode {
  const look = usePart(view.followers, 'state', () => view.look)
  return <MediaChoices key={look.slide} view={view} slideId={look.slide} />
}
function MediaChoices({ view, slideId }: Open & { readonly slideId: string }): ReactNode {
  const look = usePart(view.followers, 'state', () => view.look)
  const [selection, choose] = useState('')
  const [poster, pickPoster] = useState<File>()
  const [sending, setSending] = useState(false)
  const slide = view.entry,
    tracks = useRead(view.host, ({ reader }) => {
      const tree = slide === undefined ? undefined : reader.tree(slide.path),
        timeline = timelineOn(tree)
      return timeline === undefined
        ? undefined
        : shapesOn(tree).flatMap((shape) => {
            const track = shape.hidden ? undefined : mediaTrack(reader, shape.element, timeline.media)
            return track === undefined ? [] : [{ value: String(shape.id), says: shape.name, clip: track.clip }]
          })
    })
  if (!look.canEdit || !view.can('setMedia') || slide === undefined || look.chosenSlides !== 1) return null
  if (tracks === undefined) return null
  const current =
    tracks.find((t) => t.value === selection) ?? tracks.find((t) => t.value === look.shapes[0]?.id) ?? tracks[0]

  const send = (kind: Clip['kind'], file: File): void => {
    setSending(true)
    choose('')
    const report = () => {
      view.say(
        kind === 'audio'
          ? 'The audio upload failed. Try again'
          : 'Could not add this video. Choose a PNG or JPEG poster and try again.',
      )
    }
    add(view, slideId, file, kind, kind === 'video' ? poster : undefined)
      .catch(report)
      .finally(() => {
        setSending(false)
      })
  }
  const controls = (kind: Clip['kind']) => {
    const options = tracks.filter((t) => t.clip.kind === kind)
    return (
      <>
        {options.length === 0 ? null : (
          <Chosen
            says={kind === 'audio' ? 'Audio clip' : 'Video clip'}
            value={current?.clip.kind === kind ? current.value : ''}
            options={[...(current?.clip.kind === kind ? [] : [{ value: '', says: 'Choose a clip' }]), ...options]}
            onChoose={choose}
          />
        )}
        {current?.clip.kind === kind ? (
          <ClipEditor key={JSON.stringify(current)} view={view} id={current.value} initialClip={current.clip} />
        ) : null}
      </>
    )
  }
  return (
    <>
      <NarrationPanel view={view} slide={slideId} />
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
              if (file !== undefined) send('audio', file)
            }}
          />
        </label>
        <p>PCM WAV up to 50 MB. Trimming keeps the original audio in the editable file.</p>
        {controls('audio')}
      </Part>
      <Part title="Slide video">
        <p>Choose a poster or use the first frame. Viewers see only the poster. Trimming keeps the original MP4.</p>
        <label className="ao-press ao-choose-file" data-look="plain">
          Choose video poster
          <input
            type="file"
            accept="image/png,image/jpeg"
            disabled={sending}
            onChange={(event) => {
              pickPoster(event.currentTarget.files?.[0])
              event.currentTarget.value = ''
            }}
          />
        </label>
        {poster === undefined ? null : (
          <>
            <p>{poster.name}</p>
            <Press says="Use first frame" onPress={() => pickPoster(undefined)} />
          </>
        )}
        <label className="ao-press ao-choose-file" data-look="plain">
          Add video
          <input
            type="file"
            accept="video/mp4,.mp4"
            disabled={sending}
            onChange={(event) => {
              const [file] = event.currentTarget.files ?? []
              event.currentTarget.value = ''
              if (file !== undefined) send('video', file)
            }}
          />
        </label>
        {sending ? <p>Uploading media…</p> : null}
        {controls('video')}
      </Part>
    </>
  )
}
function ClipEditor({ view, id, initialClip }: Open & { readonly id: string; readonly initialClip: Clip }): ReactNode {
  const label = initialClip.kind === 'audio' ? 'Audio playback' : 'Video playback'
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
        {label}
        <select
          aria-label={label}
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
        says={'Save ' + initialClip.kind}
        off={!valid}
        onPress={() => {
          view.edit([setMedia(view.addressOf(id), options)], 'Edit ' + initialClip.kind + ' playback')
        }}
      />
    </>
  )
}
