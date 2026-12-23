import type { PlainElement } from '../../src/engines/plain-xml.ts'
import { attribute, child, elements, every, local, type Noted, numberOf, type Package, words } from './parts.ts'

const beside: ReadonlySet<string> = new Set(['sndAc', 'extLst'])
export function transitionFacts(noted: Noted, slide: string, root: PlainElement | undefined): void {
  const one = every(root, 'transition')[0],
    effect = elements(one).find((its) => !beside.has(local(its.name)))
  noted.say(slide + ' transition', effect === undefined ? 'none' : local(effect.name))
  if (one === undefined) return
  noted.say(slide + ' transition speed', attribute(one, 'spd') ?? 'fast')
  noted.say(slide + ' goes on after', numberOf(attribute(one, 'advTm')))
}

const phases: ReadonlyMap<string | undefined, string> = new Map([
  ['entr', 'entrance'],
  ['emph', 'emphasis'],
  ['exit', 'exit'],
])
const lasting = (clock: PlainElement | undefined): number =>
  (numberOf(attribute(clock, 'dur')) ?? 0) * (attribute(clock, 'autoRev') === '1' ? 2 : 1)
export function buildFacts(noted: Noted, slide: string, root: PlainElement | undefined): void {
  const names = new Map(every(root, 'cNvPr').map((one) => [attribute(one, 'id'), attribute(one, 'name') ?? ''])),
    steps = every(child(root, 'timing'), 'cTn').filter((one) => attribute(one, 'presetClass') !== undefined)
  noted.say(slide + ' builds', steps.length)
  for (const [n, one] of steps.entries()) {
    const place = slide + ' build ' + (n + 1),
      effects = elements(child(one, 'childTnLst')).filter((its) => local(its.name) !== 'set')
    noted.say(place + ' shape', names.get(attribute(every(one, 'spTgt')[0], 'spid')))
    noted.say(place + ' phase', phases.get(attribute(one, 'presetClass')))
    noted.say(place + ' starts', attribute(one, 'nodeType'))
    noted.say(place + ' waits', numberOf(attribute(child(one, 'stCondLst', 'cond'), 'delay')))
    noted.say(place + ' lasts', Math.max(0, ...effects.map((its) => lasting(child(its, 'cBhvr', 'cTn')))))
  }
}

export function diagramFacts(noted: Noted, place: string, file: Package, path: string, holder: PlainElement): void {
  for (const [n, one] of every(holder, 'relIds').entries()) {
    const model = file.xml(file.target(path, attribute(one, 'dm')) ?? ''),
      said = new Map(
        every(model, 'pt').map(
          (its) => [attribute(its, 'modelId'), every(child(its, 't'), 't').map(words).join('')] as const,
        ),
      ),
      joined = every(model, 'cxn')
        .filter((its) => (attribute(its, 'type') ?? 'parOf') === 'parOf')
        .map((its) => [said.get(attribute(its, 'srcId')) ?? '', said.get(attribute(its, 'destId')) ?? ''] as const)
        .filter(([above, below]) => above !== '' && below !== '')
    noted.say(
      place + ' diagram ' + (n + 1),
      joined
        .map((its) => its.join(' > '))
        .sort()
        .join(' | '),
    )
  }
}
