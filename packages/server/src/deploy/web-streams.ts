import type { Readable } from 'node:stream'
import { Schema } from 'effect'

class TooLarge extends Schema.TaggedError<TooLarge, { readonly brand: unique symbol }>()('TooLarge', {
  message: Schema.String,
}) {}

interface Limits {
  readonly most?: number
  readonly tooMuch?: () => void
  readonly left: () => void
}
export function streamOf(
  from: Readable,
  { most = Infinity, tooMuch, left }: Limits,
): ReadableStream<Uint8Array<ArrayBuffer>> {
  let taken = 0,
    stop = (): void => undefined
  return new ReadableStream<Uint8Array<ArrayBuffer>>({
    start(to) {
      const ended = (): void => {
        to.close()
      }
      const came = (part: Buffer): void => {
        taken += part.byteLength
        if (taken > most) {
          stop()
          tooMuch?.()
          to.error(new TooLarge({ message: 'This is larger than the server takes' }))
          left()
          return
        }
        to.enqueue(new Uint8Array(part))
        if ((to.desiredSize ?? 0) <= 0) from.pause()
      }
      stop = () => {
        from.off('data', came)
        from.off('end', ended)
      }
      from.on('data', came)
      from.on('end', ended)
      from.on('error', (error) => {
        to.error(error)
      })
      from.pause()
    },
    pull() {
      from.resume()
    },
    cancel() {
      stop()
      left()
    },
  })
}
