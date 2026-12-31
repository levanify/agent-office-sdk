import { Effect } from 'effect'
import type { Painter } from '../artifacts/file-tasks.ts'

export const promisedPicture =
  ({ picture }: Pick<Painter, 'picture'>) =>
  (...asked: Parameters<Painter['picture']>) =>
    Effect.runPromise(picture(...asked))
