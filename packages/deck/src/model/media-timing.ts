import { at, child, element, elementsOf, type Element } from '@office/ooxml'
import { aimedAt, holding, waiting, type Turn } from './timing-parts.ts'

export interface MediaTiming {
  readonly kind: 'audio' | 'video'
  readonly number: string
  readonly playback: 'click' | 'automatic'
  readonly durationMs: number
}
export const playEffect = ({ number, durationMs }: MediaTiming, nodeType: Turn): Element =>
  holding({ presetID: 1, presetClass: 'mediacall', presetSubtype: 0, nodeType }, waiting(0), [
    element('p:cmd', { type: 'call', cmd: 'playFrom(0.0)' }, [
      element('p:cBhvr', {}, [element('p:cTn', { dur: durationMs, fill: 'hold' }), aimedAt(number)]),
    ]),
  ])
export const effectsIn = (starts: Element | undefined): readonly Element[] =>
  starts === undefined
    ? []
    : elementsOf(starts).flatMap((start) => {
        const effects = at(start, 'p:cTn', 'p:childTnLst')
        return effects === undefined ? [] : elementsOf(effects)
      })
export const lengthsOfPlayed = (starts: Element | undefined): ReadonlyMap<string, number> =>
  new Map(
    effectsIn(starts).flatMap((effect): readonly (readonly [string, number])[] => {
      const behavior = at(effect, 'p:cTn', 'p:childTnLst', 'p:cmd', 'p:cBhvr'),
        number = at(behavior, 'p:tgtEl', 'p:spTgt')?.attributes['spid']
      return number === undefined ? [] : [[number, Number(child(behavior, 'p:cTn')?.attributes['dur'])]]
    }),
  )
const untilStopped = (): Element =>
  element('p:endCondLst', {}, [
    element('p:cond', { evt: 'onStopAudio', delay: 0 }, [element('p:tgtEl', {}, [element('p:sldTgt')])]),
  ])
export function mediaNode({ kind, number, playback, durationMs }: MediaTiming): Element {
  const target = aimedAt(number),
    clock =
      playback === 'click'
        ? element('p:cTn', { dur: durationMs, fill: 'hold' }, [
            element('p:stCondLst', {}, [element('p:cond', { evt: 'onClick', delay: 0 }, [target])]),
          ])
        : element('p:cTn', { fill: 'hold', display: 0 }, [
            waiting('indefinite'),
            ...(kind === 'audio' ? [untilStopped()] : []),
          ])
  return element(kind === 'audio' ? 'p:audio' : 'p:video', {}, [element('p:cMediaNode', {}, [clock, target])])
}
export function timingFromMedia(node: Element, played: ReadonlyMap<string, number>): MediaTiming | undefined {
  const number = at(node, 'p:cMediaNode', 'p:tgtEl', 'p:spTgt')?.attributes['spid']
  if (number === undefined) return undefined
  const length = played.get(number),
    durationMs = length ?? Number(at(node, 'p:cMediaNode', 'p:cTn')?.attributes['dur'])
  if (!Number.isSafeInteger(durationMs) || durationMs < 1) return undefined
  return {
    kind: node.name === 'p:audio' ? 'audio' : 'video',
    number,
    durationMs,
    playback: length === undefined ? 'click' : 'automatic',
  }
}
