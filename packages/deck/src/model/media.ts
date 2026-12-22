import { movieInfo, type Movie } from './movie.ts'
import { at, child, element, elementsOf, mapElements, withChildren, writeXml, type Element } from '@office/ooxml'
import type { DeckReader } from './deck.ts'
import type { MediaTiming } from './media-timing.ts'
import { readReference, referenceTo } from './relations.ts'
import { numberOfShape } from './shape-tree.ts'
import { waveDuration } from './wave.ts'

const audio = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/audio'
const video = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/video'
const media = 'http://schemas.microsoft.com/office/2007/relationships/media'
const extension = '{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}'
const namespace = 'http://schemas.microsoft.com/office/powerpoint/2010/main'

type Source =
  | { readonly kind: 'audio'; readonly format: 'audio/wav'; readonly durationMs: number }
  | (Movie & { readonly kind: 'video'; readonly format: 'video/mp4'; readonly poster: 'image/png' | 'image/jpeg' })
export type Clip = Source & {
  readonly playback: MediaTiming['playback']
  readonly startMs: number
  readonly endMs: number
  readonly fadeInMs: number
  readonly fadeOutMs: number
  readonly bookmarks: readonly { readonly name: string; readonly atMs: number }[]
}
export function sourceOf(bytes: Uint8Array, poster?: string): Source | undefined {
  if (poster === undefined) {
    const durationMs = waveDuration(bytes)
    return durationMs === undefined ? undefined : { kind: 'audio', format: 'audio/wav', durationMs }
  }
  if (poster !== 'image/png' && poster !== 'image/jpeg') return undefined
  const movie = movieInfo(bytes)
  return movie === undefined ? undefined : { ...movie, kind: 'video', format: 'video/mp4', poster }
}
export function wholeTrack(source: Source): Clip {
  return {
    ...source,
    playback: 'click',
    startMs: 0,
    endMs: source.durationMs,
    fadeInMs: 0,
    fadeOutMs: 0,
    bookmarks: [],
  }
}
export function validClip({ startMs, endMs, durationMs, fadeInMs, fadeOutMs, bookmarks }: Clip): boolean {
  return (
    [startMs, endMs, fadeInMs, fadeOutMs].every((ms) => Number.isSafeInteger(ms) && ms >= 0) &&
    startMs < endMs &&
    endMs <= durationMs &&
    fadeInMs + fadeOutMs <= endMs - startMs &&
    bookmarks.length <= 256 &&
    new Set(bookmarks.map((b) => b.name.trim())).size === bookmarks.length &&
    bookmarks.every(
      (b) =>
        b.name.trim().length > 0 &&
        b.name.length <= 200 &&
        Number.isSafeInteger(b.atMs) &&
        b.atMs >= startMs &&
        b.atMs < endMs,
    )
  )
}
function settings(path: string, clip: Clip): Element {
  const { startMs, endMs, durationMs, fadeInMs, fadeOutMs, bookmarks } = clip
  return element('p14:media', { 'xmlns:p14': namespace, 'r:embed': referenceTo(media, path) }, [
    startMs === 0 && endMs === durationMs ? undefined : element('p14:trim', { st: startMs, end: durationMs - endMs }),
    fadeInMs === 0 && fadeOutMs === 0 ? undefined : element('p14:fade', { in: fadeInMs, out: fadeOutMs }),
    bookmarks.length === 0
      ? undefined
      : element(
          'p14:bmkLst',
          {},
          bookmarks.map((b) => element('p14:bmk', { name: b.name, time: b.atMs })),
        ),
  ])
}
export function mediaPoster(picture: Element, path: string, clip: Clip): Element {
  return mapElements(picture, (node) => {
    if (node.name === 'p:cNvPr')
      return withChildren(node, [element('a:hlinkClick', { 'r:id': '', action: 'ppaction://media' })])
    if (node.name === 'p:nvPr')
      return withChildren(node, [
        element(clip.kind === 'audio' ? 'a:audioFile' : 'a:videoFile', {
          'r:link': referenceTo(clip.kind === 'audio' ? audio : video, path),
        }),
        element('p:extLst', {}, [element('p:ext', { uri: extension }, [settings(path, clip)])]),
      ])
    return node
  })
}
export function mediaTrack(deck: DeckReader, shape: Element, tracks: readonly MediaTiming[]) {
  const track = tracks.find((t) => t.number === numberOfShape(shape))
  if (track === undefined) return undefined
  const info = at(shape, 'p:nvPicPr', 'p:nvPr'),
    link = readReference(child(info, track.kind === 'audio' ? 'a:audioFile' : 'a:videoFile')?.attributes['r:link'])
  const list = child(info, 'p:extLst')
  const ext =
    list === undefined
      ? undefined
      : elementsOf(list).find((e) => e.name === 'p:ext' && e.attributes['uri'] === extension)
  const node = child(ext, 'p14:media'),
    embed = readReference(node?.attributes['r:embed'])
  if (
    node === undefined ||
    embed === undefined ||
    embed.external ||
    embed.type !== media ||
    link === undefined ||
    link.external ||
    link.type !== (track.kind === 'audio' ? audio : video) ||
    link.target !== embed.target
  )
    return undefined
  const part = deck.part(link.target)
  if (part?.content.kind !== 'bytes') return undefined
  const poster = readReference(at(shape, 'p:blipFill', 'a:blip')?.attributes['r:embed'])
  if (poster === undefined || poster.external) return undefined
  const bytes = part.content.bytes,
    source = sourceOf(bytes, track.kind === 'audio' ? undefined : deck.part(poster.target)?.type)
  if (source === undefined || source.kind !== track.kind || source.format !== part.type) return undefined
  const { durationMs } = source
  const trim = child(node, 'p14:trim'),
    fade = child(node, 'p14:fade'),
    marks = child(node, 'p14:bmkLst')
  const clip: Clip = {
    ...wholeTrack(source),
    playback: track.playback,
    startMs: Number(trim?.attributes['st'] ?? 0),
    endMs: durationMs - Number(trim?.attributes['end'] ?? 0),
    fadeInMs: Number(fade?.attributes['in'] ?? 0),
    fadeOutMs: Number(fade?.attributes['out'] ?? 0),
    bookmarks:
      marks === undefined
        ? []
        : elementsOf(marks).map((b) => ({ name: b.attributes['name'] ?? '', atMs: Number(b.attributes['time']) })),
  }
  if (
    !validClip(clip) ||
    track.durationMs !== clip.endMs - clip.startMs ||
    writeXml(node, false) !== writeXml(settings(link.target, clip), false)
  )
    return undefined
  return {
    clip,
    bytes,
    replace: (next: Clip) => mapElements(shape, (e) => (e === node ? settings(link.target, next) : e)),
  }
}
