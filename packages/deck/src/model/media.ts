import { at, child, element, elementsOf, mapElements, withChildren, writeXml, type Element } from '@office/ooxml'
import type { DeckReader } from './deck.ts'
import type { MediaTiming } from './media-timing.ts'
import { readReference, referenceTo } from './relations.ts'
import { numberOfShape } from './shape-tree.ts'
import { waveDuration } from './wave.ts'

const audio = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/audio'
const media = 'http://schemas.microsoft.com/office/2007/relationships/media'
const extension = '{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}'
const namespace = 'http://schemas.microsoft.com/office/powerpoint/2010/main'

export interface Clip {
  readonly kind: 'audio'
  readonly format: 'audio/wav'
  readonly durationMs: number
  readonly playback: MediaTiming['playback']
  readonly startMs: number
  readonly endMs: number
  readonly fadeInMs: number
  readonly fadeOutMs: number
  readonly bookmarks: readonly { readonly name: string; readonly atMs: number }[]
}
export function wholeTrack(durationMs: number): Clip {
  return {
    kind: 'audio',
    format: 'audio/wav',
    durationMs,
    playback: 'click',
    startMs: 0,
    endMs: durationMs,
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
export function audioPoster(picture: Element, path: string, clip: Clip): Element {
  return mapElements(picture, (node) => {
    if (node.name === 'p:cNvPr')
      return withChildren(node, [element('a:hlinkClick', { 'r:id': '', action: 'ppaction://media' })])
    if (node.name === 'p:nvPr')
      return withChildren(node, [
        element('a:audioFile', { 'r:link': referenceTo(audio, path) }),
        element('p:extLst', {}, [element('p:ext', { uri: extension }, [settings(path, clip)])]),
      ])
    return node
  })
}
export function audioTrack(deck: DeckReader, shape: Element, tracks: readonly MediaTiming[]) {
  const track = tracks.find((t) => t.number === numberOfShape(shape))
  if (track === undefined) return undefined
  const info = at(shape, 'p:nvPicPr', 'p:nvPr'),
    link = readReference(child(info, 'a:audioFile')?.attributes['r:link'])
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
    link.type !== audio ||
    link.target !== embed.target
  )
    return undefined
  const part = deck.part(link.target)
  if (part?.type !== 'audio/wav' || part.content.kind !== 'bytes') return undefined
  const bytes = part.content.bytes,
    durationMs = waveDuration(bytes)
  if (durationMs === undefined) return undefined
  const trim = child(node, 'p14:trim'),
    fade = child(node, 'p14:fade'),
    marks = child(node, 'p14:bmkLst')
  const clip: Clip = {
    ...wholeTrack(durationMs),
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
