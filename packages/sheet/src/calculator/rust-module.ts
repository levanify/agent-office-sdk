type Numbers<Count extends number, Found extends readonly number[] = []> = Found['length'] extends Count
  ? Found
  : Numbers<Count, [...Found, number]>
type Taking<Count extends number> = (...given: Numbers<Count>) => number

export interface RustExports {
  readonly room_for: Taking<1>
  readonly open: Taking<2>
  readonly function_number: Taking<1>
  readonly word: Taking<2>
  readonly word_at: Taking<2>
  readonly add_shape: Taking<2>
  readonly put_cells: Taking<3>
  readonly run: Taking<2>
  readonly calm_loops: Taking<2>
  readonly tell: Taking<2>
  readonly look_at: Taking<4>
  readonly peek: Taking<4>
  readonly gather: Taking<6>
  readonly settled: Taking<4>
  readonly order_at: Taking<4>
  readonly last_order: Taking<1>
  readonly put_awake: Taking<6>
  readonly begin_change: Taking<3>
  readonly next_round: Taking<1>
  readonly touch_reader: Taking<9>
  readonly note_changed: Taking<4>
  readonly only_wanted: Taking<1>
  readonly want: Taking<4>
  readonly reshape: Taking<6>
  readonly was_reached: Taking<4>
  readonly work_needs: Taking<1>
  readonly touch: Taking<4>
  readonly reach: Taking<2>
  readonly is_touched: Taking<6>
  readonly grew_unsure: Taking<1>
  readonly changed: Taking<1>
  readonly end_change: Taking<2>
  readonly dependents: Taking<5>
  readonly listed: Taking<2>
  readonly of_shapes: Taking<2>
  readonly settle: Taking<1>
  readonly give_at: Taking<5>
  readonly tell_block: Taking<3>
  readonly spread_at: Taking<4>
  readonly is_owned: Taking<6>
  readonly ask_where_covered: Taking<6>
  readonly list_at: Taking<4>
  readonly forget_list: Taking<4>
  readonly note_list: Taking<6>
  readonly put_off_lists: Taking<2>
  readonly is_later: Taking<4>
  readonly take_up_carried: Taking<1>
  readonly drop_carried: Taking<1>
  readonly is_carried: Taking<4>
  readonly offered: Taking<4>
  readonly later_reads: Taking<1>
  readonly later_count: Taking<1>
}
export interface RustHost {
  readonly workOut: (sheet: number, row: number, column: number) => number
  readonly goRound: (count: number) => number
  readonly circleStands: (count: number) => void
  readonly circleSolved: (count: number, rounds: number, residual: number) => void
  readonly lend: (count: number) => number
  readonly numberIn: (text: string) => number | undefined
  readonly compare: (a: string, b: string) => number
  readonly same: (a: string, b: string) => boolean
  readonly textOf: (n: number) => string
}
export interface RustEngine {
  readonly calls: RustExports
  readonly buffer: () => ArrayBufferLike
  readonly textAt: (at: number, length: number) => string
  readonly putText: (text: string, at: number, most: number) => number
}
export interface RustModule {
  readonly leastFormulas: number
  readonly start: (host: RustHost) => RustEngine
  readonly hasStopped: (error: unknown) => boolean
}
