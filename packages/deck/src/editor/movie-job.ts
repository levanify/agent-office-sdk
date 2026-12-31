import { Effect } from 'effect'
import { saveFile } from '@office/draw/editor'
import { guarded, OneAtATime } from '@office/draw/editor/effect'
import type { DeckView } from './deck-view.ts'
import { renderMovie, type MovieChoice } from './movie-render.ts'

export type MovieState =
  { readonly step: 'idle'; readonly said: string } | { readonly step: 'working'; readonly share: number }
function titleOf(title: string): string {
  const name = title.replace(/[\\/:*?"<>|]/g, ' ').trim()
  return name === '' ? 'Deck' : name
}
export function movieJob(view: DeckView, update: (state: MovieState) => void) {
  const job = new OneAtATime()
  const say = (said: string): void => {
    update({ step: 'idle', said })
  }
  const start = (choice: MovieChoice): void => {
    if (job.running) return
    const name = `${titleOf(view.deck.title)}.mp4`,
      made = renderMovie(view, choice, (share) => {
        update({ step: 'working', share })
      })
    update({ step: 'working', share: 0 })
    job.start(
      Effect.match(guarded(made), {
        onSuccess: (result) => {
          if ('why' in result) {
            say(result.why)
            return
          }
          saveFile(name, result.bytes)
          say(`Saved a movie of ${(result.durationMs / 1000).toFixed(1)} seconds`)
        },
        onFailure: ({ message }) => {
          say(`The movie was not made. ${message}`)
        },
      }),
    )
  }
  const mount = (_panel: HTMLDivElement): (() => void) => {
    return () => {
      job.stop()
    }
  }
  return {
    start,
    mount,
    cancel: () => {
      job.stop()
      say('Stopped. No movie was saved')
    },
  }
}
