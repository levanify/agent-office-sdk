import { NotAnOfficeFile } from '@office/ooxml'
import { settingsIn, type Setting, type Settings } from './changes.ts'
import type { Stream } from './stream.ts'

const mostSettings = 4_000_000,
  mostSteps = 40_000_000,
  mostPictureBytes = 128 * 1024 * 1024
const tooOften = (): never => {
  throw new NotAnOfficeFile('This Word 97–2003 file repeats its parts more often than we read')
}
export class ReadingRoom {
  #settings = mostSettings
  #steps = mostSteps
  #pictureBytes = mostPictureBytes
  settings(part: Stream): Settings {
    const out: Setting[] = []
    for (const one of settingsIn(part)) {
      if (--this.#settings < 0) tooOften()
      out.push(one)
    }
    return out
  }
  steps(count: number): void {
    this.#steps -= count
    if (this.#steps < 0) tooOften()
  }
  picture(bytes: number): void {
    this.#pictureBytes -= bytes
    if (this.#pictureBytes < 0) throw new NotAnOfficeFile('The pictures of this Word 97–2003 file are too large')
  }
}
