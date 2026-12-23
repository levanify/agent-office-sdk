import type { FontBook } from '../fonts/font-book.ts'
import type { FontFace } from '../fonts/font-face.ts'
import type { Glyph, Instruction } from '../model/drawing.ts'
import type { PathMaker } from './canvas.ts'

type Run = Extract<Instruction, { readonly kind: 'glyphs' }>
interface Outline {
  readonly letters: string
  readonly numbers: Float64Array
}
const runsKept = 24_000
const pathsPerGeneration = 12_000

export class RunPaths<Path extends PathMaker> {
  readonly #make: (path?: string) => Path
  readonly #fonts: FontBook
  readonly #outlines = new Map<FontFace, Map<number, Outline>>()
  readonly #recent = new Map<Run, Path>()
  readonly #order: Run[] = []
  #next = 0
  readonly #plain = new Recent<Path>()
  constructor(make: (path?: string) => Path, fonts: FontBook) {
    this.#make = make
    this.#fonts = fonts
  }
  readonly path = (path: string): Path => this.#plain.get(path, () => this.#make(path))
  readonly run = (run: Run, first: Glyph): Path => {
    const known = this.#recent.get(run)
    if (known !== undefined) return known
    const path = this.#make(),
      face = this.#fonts.face(run.font)
    for (const glyph of run.glyphs)
      trace(path, this.#outline(face, glyph.id), glyph.x - first.x, glyph.y - first.y, run.size / face.unitsPerEm)
    const oldest = this.#order[this.#next]
    if (oldest !== undefined) this.#recent.delete(oldest)
    this.#order[this.#next] = run
    this.#next = (this.#next + 1) % runsKept
    this.#recent.set(run, path)
    return path
  }
  #outline(face: FontFace, id: number): Outline {
    const inFace = this.#outlines.get(face) ?? new Map<number, Outline>(),
      known = inFace.get(id)
    if (known !== undefined) return known
    const path = face.outline(id),
      outline = {
        letters: path.replace(/[^A-Za-z]/g, ''),
        numbers: Float64Array.from(path.match(/-?[\d.]+/g) ?? [], Number),
      }
    inFace.set(id, outline)
    this.#outlines.set(face, inFace)
    return outline
  }
}
function trace(path: PathMaker, { letters, numbers }: Outline, right: number, down: number, scale: number): void {
  const x = (i: number): number => right + (numbers[i] ?? 0) * scale,
    y = (i: number): number => down - (numbers[i] ?? 0) * scale
  let at = 0
  for (const letter of letters) {
    if (letter === 'M') {
      path.moveTo(x(at), y(at + 1))
      at += 2
    } else if (letter === 'L') {
      path.lineTo(x(at), y(at + 1))
      at += 2
    } else if (letter === 'Q') {
      path.quadraticCurveTo(x(at), y(at + 1), x(at + 2), y(at + 3))
      at += 4
    } else if (letter === 'C') {
      path.bezierCurveTo(x(at), y(at + 1), x(at + 2), y(at + 3), x(at + 4), y(at + 5))
      at += 6
    } else path.closePath()
  }
}

class Recent<Value> {
  #now = new Map<string, Value>()
  #before = new Map<string, Value>()
  readonly get = (key: string, make: () => Value): Value => {
    const here = this.#now.get(key)
    if (here !== undefined) return here
    const value = this.#before.get(key) ?? make()
    if (this.#now.size >= pathsPerGeneration) {
      this.#before = this.#now
      this.#now = new Map()
    }
    this.#now.set(key, value)
    return value
  }
}
