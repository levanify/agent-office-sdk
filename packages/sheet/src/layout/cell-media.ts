import { canDraw, naturalSize, pictureSize, type Frame } from '@office/draw'
import type { WorkbookReader } from '../model/workbook.ts'
import type { CellLook } from './cell-looks.ts'
import type { CellPicture } from './cell-text.ts'

type Size = Pick<Frame, 'width' | 'height'>
const gap = 0.75
export class CellMedia {
  readonly #book: WorkbookReader
  readonly #sizes = new Map<string, Size | undefined>()
  constructor(book: WorkbookReader) {
    this.#book = book
  }
  #size(part: string): Size | undefined {
    if (this.#sizes.has(part)) return this.#sizes.get(part)
    const bytes = this.#book.keptPart(part),
      size = bytes === undefined || !canDraw(bytes) ? undefined : (pictureSize(bytes) ?? naturalSize(bytes))
    if (bytes !== undefined) this.#sizes.set(part, size)
    return size
  }
  readonly drawn = (part: string, look: CellLook, frame: Frame, of: string): CellPicture | undefined => {
    const size = this.#size(part),
      wide = frame.width - 2 * gap,
      high = frame.height - 2 * gap
    if (size === undefined || wide <= 0 || high <= 0) return undefined
    const scale = Math.min(wide / size.width, high / size.height),
      width = size.width * scale,
      height = size.height * scale,
      { across, down } = look.style.alignment,
      left = across === 'left' ? 0 : across === 'right' ? 1 : 0.5,
      top = down === 'top' ? 0 : down === 'bottom' ? 1 : 0.5
    return {
      instructions: [
        {
          kind: 'picture',
          media: part,
          frame: {
            x: frame.x + gap + (wide - width) * left,
            y: frame.y + gap + (high - height) * top,
            width,
            height,
          },
          of,
        },
      ],
      left: frame.x,
      right: frame.x + frame.width,
      reaches: false,
      notExact: [],
    }
  }
}
