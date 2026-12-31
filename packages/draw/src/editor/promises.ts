import { Effect } from 'effect'
import type { FontBook } from '../fonts/font-book.ts'
import * as clipboard from './hooks/clipboard.ts'
import type { CopiedCells } from './hooks/copied-cells.ts'
import type { Lifetime } from './hooks/lifetime.ts'
import * as frames from './hooks/movie-frames.ts'
import * as movies from './hooks/movie-writer.ts'
import * as recordings from './hooks/narration.ts'
import * as pictures from './hooks/open-picture.ts'
import { answered, asked } from './hooks/page-runner.ts'
import * as cells from './hooks/picture-of-cells.ts'
import * as prints from './hooks/print-pictures.ts'
import * as posters from './hooks/video-poster.ts'

export const putOnClipboard = (clip: clipboard.Clip): Promise<void> => answered(clipboard.putOnClipboard(clip))
export const readClipboard = (): Promise<clipboard.Clip> => answered(clipboard.readClipboard())
export const pictureOfCells = (host: cells.Asker, from: CopiedCells): Promise<cells.PictureOfCells | undefined> =>
  answered(cells.pictureOfCells(host, from))
export const openPicture = (bytes: Uint8Array, fonts: FontBook): Promise<pictures.OpenPicture | undefined> =>
  answered(pictures.openPicture(bytes, fonts))
export const pngRendition = (art: Uint8Array): Promise<Uint8Array> => answered(pictures.pngRendition(art))
export const videoPoster = (file: File): Promise<Uint8Array> => answered(posters.videoPoster(file))
export const printPictures = (title: string, pages: readonly prints.PrintedPage[]): Promise<void> =>
  answered(prints.printPictures(title, pages))

export interface MovieFrames {
  readonly at: (ms: number) => Promise<CanvasImageSource>
  readonly close: () => void
}
export const movieFrames = (bytes: Uint8Array): Promise<MovieFrames> =>
  answered(Effect.map(frames.movieFrames(bytes), ({ at, close }) => ({ at: (ms: number) => answered(at(ms)), close })))

type Movie = Omit<movies.MovieRequest, 'paint'> & {
  readonly paint: (context: OffscreenCanvasRenderingContext2D, ms: number) => Promise<void> | void
  readonly life: Lifetime
}
const closed = (life: Lifetime): Effect.Effect<undefined> =>
  Effect.callback((resume) => Effect.sync(life.until(() => resume(Effect.succeed(undefined)))))
export const rested = (life: Lifetime, milliseconds: number): Promise<void> =>
  answered(Effect.raceFirst(closed(life), Effect.sleep(milliseconds)))
export const writesMovies = (
  size: Pick<Movie, 'width' | 'height' | 'framesPerSecond'>,
  sound: boolean,
): Promise<boolean> => answered(movies.writesMovies(size, sound))
export const writtenMovie = ({ paint, life, ...request }: Movie): Promise<Uint8Array | undefined> => {
  const painted = (context: OffscreenCanvasRenderingContext2D, ms: number) =>
    asked(async () => {
      await paint(context, ms)
    })
  return answered(Effect.raceFirst(closed(life), movies.writtenMovie({ ...request, paint: painted })))
}

export function narration(update: (state: recordings.Recording) => void) {
  const { attach, ...its } = recordings.narration(update)
  return {
    ...its,
    attach: (
      file: File,
      send: (file: File) => Promise<string>,
      apply: (upload: string, poster: string | undefined) => void,
    ): Promise<void> => answered(attach(file, (one) => asked(() => send(one)), apply)),
  }
}
