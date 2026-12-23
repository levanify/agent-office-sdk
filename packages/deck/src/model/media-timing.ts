import { at, element, type Element } from '@office/ooxml'
export interface MediaTiming {
  readonly kind: 'audio' | 'video'
  readonly number: string
  readonly playback: 'click' | 'automatic'
  readonly durationMs: number
}
export function mediaNode(track: MediaTiming, id: number): Element {
  const target = element('p:tgtEl', {}, [element('p:spTgt', { spid: track.number })])
  const start =
    track.playback === 'click'
      ? element('p:cond', { evt: 'onClick', delay: 0 }, [target])
      : element('p:cond', { delay: 0 })
  const clock = element('p:cTn', { id, dur: track.durationMs, fill: 'hold' }, [element('p:stCondLst', {}, [start])])
  return element(track.kind === 'audio' ? 'p:audio' : 'p:video', {}, [element('p:cMediaNode', {}, [clock, target])])
}
export function timingFromMedia(node: Element): MediaTiming | undefined {
  const number = at(node, 'p:cMediaNode', 'p:tgtEl', 'p:spTgt')?.attributes['spid']
  const clock = at(node, 'p:cMediaNode', 'p:cTn')
  const durationMs = Number(clock?.attributes['dur'])
  if (number === undefined || !Number.isSafeInteger(durationMs) || durationMs < 1) return undefined
  return {
    kind: node.name === 'p:audio' ? 'audio' : 'video',
    number,
    durationMs,
    playback: at(clock, 'p:stCondLst', 'p:cond')?.attributes['evt'] === 'onClick' ? 'click' : 'automatic',
  }
}
