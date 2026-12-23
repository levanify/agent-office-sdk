import { Lifetime, saveFile } from '@office/draw/editor'
import type { DeckView } from './deck-view.ts'
import { renderMovie, type MovieChoice } from './movie-render.ts'

export type MovieState =
  { readonly step: 'idle'; readonly said: string } | { readonly step: 'working'; readonly share: number }
function titleOf(title: string): string {
  const name = title.replace(/[\\/:*?"<>|]/g, ' ').trim()
  return name === '' ? 'Deck' : name
}
export function movieJob(view: DeckView, update: (state: MovieState) => void) {
  let current: Lifetime | undefined
  const stop = (said: string): void => {
    current?.close()
    current = undefined
    update({ step: 'idle', said })
  }
  const start = (choice: MovieChoice): void => {
    if (current !== undefined) return
    const life = new Lifetime(),
      name = `${titleOf(view.deck.title)}.mp4`
    const finish = (said: string): void => {
      if (current === life) stop(said)
    }
    const report = (error: unknown): void => {
      finish(error instanceof Error ? `The movie was not made. ${error.message}` : 'The movie was not made')
    }
    current = life
    update({ step: 'working', share: 0 })
    renderMovie(
      view,
      choice,
      (share) => {
        if (life.open) update({ step: 'working', share })
      },
      life,
    )
      .then((result) => {
        if (!life.open || result === undefined) return
        if ('why' in result) {
          stop(result.why)
          return
        }
        saveFile(name, result.bytes)
        stop(`Saved a movie of ${(result.durationMs / 1000).toFixed(1)} seconds`)
      })
      .catch(report)
  }
  const mount = (_panel: HTMLDivElement): (() => void) => {
    return () => {
      current?.close()
      current = undefined
    }
  }
  return {
    start,
    mount,
    cancel: () => {
      stop('Stopped. No movie was saved')
    },
  }
}
