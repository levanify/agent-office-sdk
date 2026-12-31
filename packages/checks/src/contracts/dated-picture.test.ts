import { Schema } from 'effect'
import { readFileSync } from 'node:fs'
import { isRefusal, OpenArtifact, Recorded } from '@office/core'
import { deck, read } from '@office/deck'
import { expect, it } from 'vitest'
import { Histories } from './histories.ts'

const published = Schema.decodeUnknownSync(Histories)(
  JSON.parse(readFileSync(new URL('../../contract/2026-12-19-histories.json', import.meta.url), 'utf8')),
).deck
const place = 'Slide 2/Picture 3'
const ask = { after: undefined, limit: 500, role: 'owner' } as const
function sample() {
  const step = published.steps.find((s) => s.edit === 'rename')
  const start = step === undefined ? undefined : published.starts[step.start]
  if (step === undefined || start === undefined) throw Error('Expected the original presentation')
  return {
    file: new OpenArtifact(deck, Buffer.from(start, 'base64')),
    change: Schema.decodeUnknownSync(Recorded)(step.recorded),
  }
}
it('C09 reads a dated picture consistently across presentation replay, inspection and undo [cap:GATE-527]', () => {
  const { file, change } = sample()
  const now = () => read(file.reader, { ...ask, what: 'object', place })
  const current = now()
  if (isRefusal(current)) throw Error(current.message)
  const picture = current.objects?.[0]
  if (!picture) throw Error('Missing picture')
  expect(picture).toHaveProperty('picture.frame')
  expect(picture).toHaveProperty('picture.effects')
  expect(picture).toHaveProperty('connectionSites')
  const historical = { place, id: picture.id, kind: picture.kind, text: picture.text }
  const inspect = () => {
    for (const what of ['content', 'object'] as const) {
      for (const target of what === 'content' ? [place, undefined] : [place]) {
        const result = read(file.reader, { ...ask, what, place: target, historyDisplay: '2026-12-19' })
        if (isRefusal(result)) throw Error(result.message)
        const entry = (what === 'content' ? result.text : result.objects)?.find((item) => item.place === place)
        expect(Object.keys(entry ?? {}).sort()).toEqual(['id', 'kind', 'place', 'text'])
        expect(entry).toEqual(historical)
      }
    }
    const live = now()
    if (isRefusal(live)) throw Error(live.message)
    expect(live.objects).toEqual(current.objects)
  }
  inspect()
  file.replay(change)
  inspect()
  file.takeBack(change)
  inspect()
})
it('C09 refuses absent presentation targets on both displays [cap:GATE-527]', () => {
  const { file } = sample()
  for (const historyDisplay of ['2026-12-19', undefined] as const) {
    const result = read(file.reader, { ...ask, what: 'object', place: 'Slide 999/Picture 3', historyDisplay })
    expect(isRefusal(result)).toBe(true)
  }
})
