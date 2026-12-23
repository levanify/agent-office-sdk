import { moviePlan } from '@office/deck'
import { expect, it } from 'vitest'
import { TryDeck } from './try-deck.ts'

function show() {
  const deck = new TryDeck()
  for (let i = 0; i < 5; i++)
    deck.does({ edit: 'addSlide', layout: 'Title Only', where: 'end', title: `Part ${i + 1}` })
  return deck
}
const times = (deck: TryDeck, stillMs = 3000) => {
  const plan = moviePlan(deck.deck, stillMs)
  return plan.parts.map((p) => [deck.deck.numberOf(p.slide), p.startMs, p.durationMs])
}
it('D12 plans the slides of the saved show once, in order, with saved times and a time for the others [cap:SL-65]', () => {
  const deck = show()
  deck.does({ edit: 'setSlide', slide: 'Slide 2', advanceMs: 1500 })
  deck.does({ edit: 'setSlide', slide: 'Slide 3', hidden: true })
  deck.does({ edit: 'setShow', loop: true, slides: { from: 2, to: 4 } })
  expect(times(deck)).toEqual([
    [2, 0, 1500],
    [4, 1500, 3000],
  ])
  deck.does({ edit: 'setShow', loop: false, slides: null })
  expect(times(deck, 1000)).toEqual([
    [1, 0, 1000],
    [2, 1000, 1500],
    [4, 2500, 1000],
    [5, 3500, 1000],
  ])
  expect(moviePlan(deck.deck, 1000).durationMs).toBe(4500)
})
it('D11 D12 gives a slide enough time for its transition, builds and automatic clips and leaves clips that wait for a click still [cap:SL-65]', () => {
  const deck = show()
  deck.does({ edit: 'setMedia', at: 'Slide 1', upload: 'u_audio', name: 'Voice', playback: 'automatic', startMs: 200 })
  deck.does({ edit: 'setMedia', at: 'Slide 1', upload: 'u_audio', name: 'Bell' })
  const builds = [{ at: 'Slide 2/Title 1', phase: 'exit', durationMs: 900, delayMs: 700 }]
  deck.does({ edit: 'setBuilds', slide: 'Slide 2', builds })
  deck.does({ edit: 'setSlide', slide: 'Slide 2', transition: 'morph', transitionSpeed: 'slow' })
  deck.does({ edit: 'setSlide', slide: 'Slide 3', transition: 'push', transitionSpeed: 'med' })
  const { parts, waits } = moviePlan(deck.deck, 100)
  expect(waits).toBe(1)
  expect(parts.map((p) => p.durationMs)).toEqual([1800, 2600, 650, 100, 100])
  expect(parts.map((p) => p.clips.map((c) => [c.clip.startMs, c.clip.endMs]))).toEqual([[[200, 2000]], [], [], [], []])
  expect(parts.map((p) => p.morphFrom)).toEqual([undefined, parts[0]?.slide, undefined, undefined, undefined])
  deck.does({ edit: 'setSlide', slide: 'Slide 1', hidden: true })
  const [first] = moviePlan(deck.deck, 100).parts
  expect([first?.morphFrom, first?.durationMs]).toEqual([undefined, 1600])
})
it('D11 plans sound for an audio clip and none for a silent video, so that neither is lost without a word [cap:SL-65]', () => {
  const deck = show()
  deck.does({ edit: 'setMedia', at: 'Slide 1', upload: 'u_audio', name: 'Voice', playback: 'automatic' })
  deck.does({
    edit: 'setMedia',
    at: 'Slide 2',
    upload: 'u_video',
    poster: 'u_poster',
    name: 'Clip',
    playback: 'automatic',
  })
  const { parts } = moviePlan(deck.deck, 100)
  expect(parts.slice(0, 2).map((p) => p.clips.map((c) => [c.clip.kind, c.heard]))).toEqual([
    [['audio', true]],
    [['video', false]],
  ])
})
