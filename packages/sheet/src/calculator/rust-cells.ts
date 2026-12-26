import type { IsOver, Steps } from '@office/core'
import { compareText } from '@office/draw'
import { errorCodes, type Scalar } from '../model/cell.ts'
import type { FormulaShape } from '../model/formula-shape.ts'
import { legacyGeneration, type Calculation, type WorkbookReader } from '../model/workbook.ts'
import { sameWords } from '../values/comparing.ts'
import { generalText } from '../values/reading.ts'
import { numberIn } from '../values/typed-number.ts'
import type { Range } from '../values/value.ts'
import type { CellNode, Spot } from './cell-node.ts'
import { Gathered } from './gathered.ts'
import type { ListSize, WrittenList } from './kept-lists.ts'
import type { LendingRoom, LentFunctions } from './lent-functions.ts'
import { PlacedShapes, type PlacedShape } from './placed-shapes.ts'
import { answers, rounds, type CellAt, type ChangedCell, type Listeners } from './rust-answers.ts'
import { LaterCells } from './rust-later.ts'
import type { RustEngine, RustExports, RustModule } from './rust-module.ts'
import type { ShapeEncoder } from './rust-shapes.ts'
import type { ShiftedReferences } from './shifted-references.ts'

const batch = 4_096,
  mostNumbers = 0x7fff_ffff,
  numbersEach = 6,
  bytesEach = 24,
  nowhere = 0xff_ff_ff_ff,
  needed = 8,
  stepsAtOnce = 256,
  columnBits = 65_536

const leastNamedShare = 10
const putBits = (view: DataView, at: number, tag: number, bits: number): void =>
  tag === 1 ? view.setFloat64(at, bits, true) : view.setBigUint64(at, BigInt(bits), true)
export class RustCells {
  readonly #home: RustEngine
  readonly #engine: RustExports
  readonly #at: number
  readonly later: LaterCells
  readonly #words = new Map<string, number>()
  readonly #texts: string[] = []
  readonly #shapes: PlacedShapes[] = []
  #shifted: ShiftedReferences | undefined
  readonly #named: number[] = []
  readonly #functions = new Map<string, number>()
  readonly #numbers = new Uint32Array(batch * numbersEach)
  readonly #values = new Float64Array(this.#numbers.buffer)
  readonly #oldRules: ReadonlySet<number>
  #encoder: ShapeEncoder | undefined
  #listeners: Listeners | undefined
  #count = 0
  #shapesAdded = 0
  #sheet = 0
  #view: DataView
  #isRunning = false
  #isOpened = false
  constructor(module: RustModule, book: WorkbookReader) {
    const { date1904, legacyCalcId } = book.calculation
    this.#home = module.start({
      workOut: (sheet, row, column) => answers[this.#listeners?.answer({ sheet, row, column }) ?? 'unsettled'],
      goRound: (count) => rounds(this.#listeners?.goRound(this.#placed(count))),
      circleStands: (count) => this.#listeners?.circleStands?.(this.#placed(count)),
      circleSolved: (count, rounds, residual) => this.#listeners?.circleSolved?.(this.#placed(count), rounds, residual),
      lend: (count) => this.#lent?.lend(count, this.#room) ?? 0,
      numberIn: (text) => numberIn(text, { date1904 }),
      compare: compareText,
      same: sameWords,
      textOf: generalText,
    })
    this.#engine = this.#home.calls
    this.#at = this.#engine.open(Number(date1904), Number(legacyGeneration(legacyCalcId) === 15))
    this.#oldRules = new Set(book.sheets.flatMap((s, i) => (s.parts.oldFormulaRules === true ? [i] : [])))
    this.#view = new DataView(this.#home.buffer())
    this.later = new LaterCells(this.#engine, this.#at, this.#room)
  }
  #held: ReadonlySet<CellNode> = new Set()
  readonly hold = (nodes: ReadonlySet<CellNode>): void => {
    this.#held = nodes
  }
  readonly isHeld = (node: CellNode): boolean => this.#held.has(node)
  get isRunning(): boolean {
    return this.#isRunning
  }
  get isOpened(): boolean {
    return this.#isOpened
  }
  get lastOrder(): number {
    return this.#engine.last_order(this.#at)
  }
  get bytes(): number {
    return this.#home.buffer().byteLength
  }
  #lent: LentFunctions | undefined
  readonly #room: LendingRoom = {
    words: (count) => new DataView(this.#home.buffer(), this.#engine.room_for(count * 8), count * 8),
    valueOf: (tag, bits) => this.#valueOf(tag, bits),
    numberOf: (text) => this.numberOf(text),
  }
  readonly encodeWith = (encoder: ShapeEncoder, lent: LentFunctions, shifted?: ShiftedReferences): void => {
    this.#shifted = shifted
    this.#encoder = encoder
    this.#lent = lent
  }
  readonly listenTo = (listeners: Listeners): void => {
    this.#listeners = listeners
  }
  readonly #put = (text: string): number => {
    const most = text.length * 3 + 8,
      at = this.#engine.room_for(most)
    return this.#home.putText(text, at, most)
  }
  readonly numberOf = (text: string): number => {
    const known = this.#words.get(text)
    if (known !== undefined) return known
    const made = this.#engine.word(this.#at, this.#put(text))
    this.#words.set(text, made)
    this.#texts[made] = text
    return made
  }
  readonly functionNumber = (name: string): number => {
    const known = this.#functions.get(name) ?? this.#engine.function_number(this.#put(name))
    this.#functions.set(name, known)
    return known
  }
  #shapeOf(shape: FormulaShape, at: Spot): PlacedShape {
    const on = (this.#shapes[at.sheet] ??= new PlacedShapes(this.#shifted)),
      known = on.find(shape, at)
    if (known !== undefined) return known
    const encoded = this.#encoder?.codeOf(shape, at, !this.#oldRules.has(at.sheet)),
      code = encoded?.code ?? [3, 0],
      room = this.#engine.room_for(code.length * 4 + 8)
    new Int32Array(this.#home.buffer(), room, code.length).set(code)
    const isWhole = this.#engine.add_shape(this.#at, code.length) !== 0 && encoded?.isWhole === true && !encoded.isList,
      made = { number: this.#shapesAdded++, isWhole }
    if (encoded?.hasNames === true) this.#named.push(made.number)
    if (code[0] === 1) this.#mayHaveLists = true
    on.keep(shape, at, made)
    return made
  }
  #mayHaveLists = false
  get mayHaveLists(): boolean {
    return this.#mayHaveLists
  }
  readonly #shown = new Map<number, number>()
  readonly putShown = (at: CellAt, from: { readonly row: number; readonly column: number }, value: Scalar): void => {
    this.put(at, value, this.#shownFrom(from.row - at.row, from.column - at.column))
  }
  #shownFrom(down: number, right: number): number {
    const key = down * columnBits + right,
      known = this.#shown.get(key) ?? this.#add([2, 1, -1, 0, down, right, down, right])
    this.#shown.set(key, known)
    return known
  }
  readonly onlyWanted = (): void => void this.#engine.only_wanted(this.#at)
  readonly want = ({ sheet, row, column }: CellAt): void => void this.#engine.want(this.#at, sheet, row, column)
  readonly nextRound = (): void => {
    this.#gathered.clear()
    this.#engine.next_round(this.#at)
  }
  readonly adopt = ({ sheet, row, column }: CellAt, owner: CellAt | undefined, value: Scalar): void => {
    const shape = owner === undefined ? nowhere : this.#shownFrom(owner.row - row, owner.column - column)
    this.#engine.reshape(this.#at, sheet, row, column, this.#written(value), shape)
  }
  #add(code: readonly number[]): number {
    const room = this.#engine.room_for(code.length * 4 + 8)
    new Int32Array(this.#home.buffer(), room, code.length).set(code)
    this.#engine.add_shape(this.#at, code.length)
    return this.#shapesAdded++
  }
  readonly takes = (shape: FormulaShape, at: Spot): boolean => this.#shapeOf(shape, at).isWhole
  readonly put = ({ sheet, row, column }: CellAt, value: Scalar, shape = nowhere): void => {
    if (sheet !== this.#sheet || this.#count === batch) this.flush()
    this.#sheet = sheet
    const [tag, bits] = this.#packed(value),
      from = this.#count++ * numbersEach
    this.#numbers[from] = row
    this.#numbers[from + 1] = column
    this.#numbers[from + 2] = tag
    this.#numbers[from + 3] = shape
    if (tag === 1) this.#values[from / 2 + 2] = bits
    else {
      this.#numbers[from + 4] = bits
      this.#numbers[from + 5] = 0
    }
  }
  readonly putFormula = (at: Spot, value: Scalar, shape: FormulaShape | undefined): void => {
    if (shape === undefined) this.put(at, value, this.#bare())
    else {
      this.#formulas++
      this.put(at, value, this.#shapeOf(shape, at).number)
    }
  }
  readonly forgetShapes = (): void => void this.#shapes.splice(0)
  #bareShape: number | undefined
  #bare(): number {
    return (this.#bareShape ??= this.#add([3, 0]))
  }
  flush(): void {
    if (this.#count === 0) return
    const room = this.#engine.room_for(batch * bytesEach)
    new Uint32Array(this.#home.buffer(), room, this.#count * numbersEach).set(
      this.#numbers.subarray(0, this.#count * numbersEach),
    )
    this.#engine.put_cells(this.#at, this.#sheet, this.#count)
    this.#count = 0
  }
  #packed(value: Scalar): readonly [tag: number, bits: number] {
    if (value === null) return [0, 0]
    if (typeof value === 'number') return [1, value]
    if (typeof value === 'boolean') return [2, Number(value)]
    if (typeof value === 'string') return [3, this.numberOf(value)]
    return [4, errorCodes.indexOf(value.error)]
  }
  #unpacked(tag: number): Scalar {
    if (tag === 0) return null
    if (this.#view.buffer !== this.#home.buffer()) this.#view = new DataView(this.#home.buffer())
    const at = this.#engine.room_for(bytesEach)
    if (tag === 1) return this.#view.getFloat64(at, true)
    return this.#valueOf(tag, this.#view.getUint32(at, true))
  }
  #valueOf(tag: number, bits: number): Scalar {
    if (tag === 0) return null
    if (tag === 2) return bits !== 0
    if (tag === 3) return (this.#texts[bits] ??= this.#textOf(bits))
    const error = errorCodes[bits]
    return error === undefined ? null : { error }
  }
  #textOf(number: number): string {
    const length = this.#engine.word_at(this.#at, number),
      at = this.#engine.room_for(length)
    return this.#home.textAt(at, length)
  }
  *running(isOver: IsOver): Steps<void> {
    this.flush()
    this.#isRunning = true
    while (this.#engine.run(this.#at, stepsAtOnce) !== 0) if (isOver()) yield
    this.#isRunning = false
    this.#isOpened = true
    this.#gathered.clear()
    this.#engine.settle(this.#at)
  }
  readonly tell = (value: Scalar): void => {
    this.#engine.tell(this.#at, this.#written(value))
  }
  readonly give = ({ sheet, row, column }: CellAt, value: Scalar): void => {
    this.#engine.give_at(this.#at, sheet, row, column, this.#written(value))
  }
  readonly tellBlock = (size: { readonly rows: number; readonly columns: number }, values: readonly Scalar[]): void => {
    const packed = values.map((value) => this.#packed(value)),
      at = this.#engine.room_for(values.length * 16 + 8),
      view = new DataView(this.#home.buffer(), at)
    for (const [i, [tag, bits]] of packed.entries()) {
      view.setUint32(i * 16, tag, true)
      putBits(view, i * 16 + 8, tag, bits)
    }
    this.#engine.tell_block(this.#at, size.rows, size.columns)
  }
  readonly spread = ({ sheet, row, column }: CellAt): void => {
    this.#engine.spread_at(this.#at, sheet, row, column)
  }
  readonly isOwned = ({ sheet, row, column }: CellAt, owner: CellAt): boolean =>
    this.#engine.is_owned(this.#at, sheet, row, column, owner.row, owner.column) !== 0
  readonly listAt = ({ sheet, row, column }: CellAt): WrittenList | undefined => {
    const rows = this.#engine.list_at(this.#at, sheet, row, column)
    if (rows === 0) return undefined
    const [columns = 0, write = 0, undone = 0] = new Uint32Array(this.#home.buffer(), this.#engine.room_for(16), 3)
    return { rows, columns, write, undone }
  }
  readonly forgetList = ({ sheet, row, column }: CellAt): void =>
    void this.#engine.forget_list(this.#at, sheet, row, column)
  readonly noteList = ({ sheet, row, column }: CellAt, size: ListSize | undefined): void =>
    void this.#engine.note_list(this.#at, sheet, row, column, size?.rows ?? 0, size?.columns ?? 0)
  readonly askWhereCovered = ({ sheet, fromRow, fromColumn, toRow, toColumn }: Range): void =>
    void this.#engine.ask_where_covered(this.#at, sheet, fromRow, fromColumn, toRow, toColumn)
  #written(value: Scalar): number {
    const [tag, bits] = this.#packed(value),
      at = this.#engine.room_for(bytesEach)
    putBits(new DataView(this.#home.buffer()), at, tag, bits)
    return tag
  }
  readonly read = (sheet: number, row: number, column: number): Scalar => {
    const tag = this.#engine.look_at(this.#at, sheet, row, column)
    if (tag !== needed) return this.#unpacked(tag)
    this.#wait()
    return this.peek(sheet, row, column)
  }
  readonly peek = (sheet: number, row: number, column: number): Scalar =>
    this.#unpacked(this.#engine.peek(this.#at, sheet, row, column))
  readonly #gathered = new Gathered()
  readonly gather = (range: Range): void => {
    if (!this.#isRunning || this.#gathered.has(range)) return
    const { sheet, fromRow, fromColumn, toRow, toColumn } = range
    const found = this.#engine.gather(this.#at, sheet, fromRow, fromColumn, toRow, toColumn)
    if (found !== 0) this.#gathered.drop(range)
    if (found === needed) this.#wait()
  }
  #wait(): void {
    if (this.#held.size > 0 && this.#engine.work_needs(this.#at) !== 0) return
    if (this.#listeners === undefined) throw new Error('Nobody waits for these cells')
    this.#listeners.waits()
  }
  readonly isSettled = (sheet: number, row: number, column: number): boolean =>
    !this.#isRunning || this.#engine.settled(this.#at, sheet, row, column) !== 0
  readonly orderAt = (sheet: number, row: number, column: number): number =>
    this.#engine.order_at(this.#at, sheet, row, column)
  readonly putAwake = (node: CellNode, isNew = false, shape?: FormulaShape): void => {
    const { owner } = node,
      from = node.kind === 'shown' && owner?.kind === 'spilling' ? owner : undefined,
      isAlike = from !== undefined || (shape !== undefined && node.kind !== 'data table'),
      placed =
        from !== undefined
          ? this.#shownFrom(from.row - node.row, from.column - node.column)
          : shape !== undefined && isAlike
            ? this.#shapeOf(shape, node).number
            : this.#bare(),
      tag = this.#written(node.value),
      isDoubted = node.calculates && (!node.usable || node.relies) && !isNew,
      isTheirs = isNew || node.kind === 'data table',
      how = Number(node.calculates) | (Number(isDoubted) << 1) | (Number(isTheirs) << 2) | (Number(isAlike) << 3)
    this.#engine.put_awake(this.#at, node.sheet, node.row, node.column, tag, placed * 16 + how)
  }
  readonly beginChange = ({ loops, loopCount, loopChange }: Calculation): void => {
    this.#gathered.clear()
    this.#engine.begin_change(this.#at, loops ? loopCount : 0, loopChange)
  }
  readonly touch = ({ sheet, row, column }: CellAt): void => void this.#engine.touch(this.#at, sheet, row, column)
  readonly touchReader = ({ sheet, row, column }: CellAt, reads: Range): void => {
    const { fromRow, fromColumn, toRow, toColumn } = reads
    this.#engine.touch_reader(this.#at, sheet, row, column, reads.sheet, fromRow, fromColumn, toRow, toColumn)
  }
  readonly noteChanged = ({ sheet, row, column }: CellAt): void =>
    void this.#engine.note_changed(this.#at, sheet, row, column)
  readonly reach = (most: number): boolean => this.#engine.reach(this.#at, most) !== 0
  readonly isTouched = ({ sheet, fromRow, fromColumn, toRow, toColumn }: Range): boolean =>
    this.#engine.is_touched(this.#at, sheet, fromRow, fromColumn, toRow, toColumn) !== 0
  readonly isWaiting = ({ sheet, row, column }: CellAt): boolean =>
    this.#engine.is_touched(this.#at, sheet, row, column, row, column) !== 0
  readonly wasReached = ({ sheet, row, column }: CellAt): boolean =>
    this.#engine.was_reached(this.#at, sheet, row, column) !== 0
  readonly changing = (isBeyond: () => boolean): boolean => {
    this.#isRunning = true
    while (!isBeyond() && this.#engine.run(this.#at, stepsAtOnce) !== 0);
    this.#isRunning = false
    this.#gathered.clear()
    return !isBeyond() && this.#engine.grew_unsure(this.#at) === 0
  }
  readonly endChange = (keep: boolean): number => this.#engine.end_change(this.#at, Number(keep))
  get changed(): readonly ChangedCell[] {
    const count = this.#engine.changed(this.#at),
      at = this.#engine.room_for(count * 8),
      whole = new Uint32Array(this.#home.buffer(), at, count * 2).slice(),
      numbers = new Float64Array(whole.buffer),
      found: ChangedCell[] = []
    for (let i = 0; i < count; i += 3) {
      const high = whole[i * 2 + 1] ?? 0,
        tag = whole[i * 2 + 2] ?? 0,
        bits = whole[i * 2 + 4] ?? 0
      found.push({
        row: whole[i * 2] ?? 0,
        sheet: Math.floor(high / columnBits),
        column: high % columnBits,
        value: tag === 1 ? (numbers[i + 2] ?? 0) : this.#valueOf(tag, bits),
      })
    }
    return found
  }
  #placed(count: number): readonly CellAt[] {
    const at = this.#engine.room_for(count * 8),
      packed = new Uint32Array(this.#home.buffer(), at, count * 2),
      found: CellAt[] = []
    for (let i = 0; i < count * 2; i += 2) {
      const high = packed[i + 1] ?? 0
      found.push({ row: packed[i] ?? 0, sheet: Math.floor(high / columnBits), column: high % columnBits })
    }
    return found
  }
  readonly dependents = (sheet: number, row: number, column: number, most = mostNumbers): readonly CellAt[] =>
    this.#placed(this.#engine.dependents(this.#at, sheet, row, column, most))
  get differing(): readonly CellAt[] {
    return this.#placed(this.#engine.listed(this.#at, 0))
  }
  get unsure(): readonly CellAt[] {
    return this.#placed(this.#engine.listed(this.#at, 1))
  }
  get putOff(): readonly CellAt[] {
    return this.#placed(this.#engine.listed(this.#at, 2))
  }
  get carried(): readonly CellAt[] {
    return this.#placed(this.#engine.listed(this.#at, 3))
  }
  #formulas = 0
  get isMostlyNamed(): boolean {
    return this.named.length * leastNamedShare > this.#formulas
  }
  get named(): readonly CellAt[] {
    const room = this.#engine.room_for(this.#named.length * 4 + 8)
    new Uint32Array(this.#home.buffer(), room, this.#named.length).set(this.#named)
    return this.#placed(this.#engine.of_shapes(this.#at, this.#named.length))
  }
}
