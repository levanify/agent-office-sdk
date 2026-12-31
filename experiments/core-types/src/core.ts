// What every artifact type shares. Knows nothing about sheets, decks or documents.
import { type Brand, Result, Schema } from 'effect'

// ---------------------------------------------------------------- named values
// The only way to get one is to parse it, so a RowId is always a real row ID.
// `lasting` marks what means the same thing for years: IDs, and content that people typed.
// The marks are private to this file, so nothing else can be dressed up as lasting.
const lasting: unique symbol = Symbol('lasting')
const permanent: unique symbol = Symbol('permanent')
type Lasting = { readonly [lasting]: true }
type Id = Lasting & { readonly [permanent]: true }
/** These have names that a package can write down when it is built. The marks inside stay private to this file. The last two fields let an ID name the entries of a list. */
export type LastingIdOf<Name extends string, Prefix extends string> = `${Prefix}${string}` & Id & Brand.Brand<Name>
export interface LastingIdSchema<Name extends string, Prefix extends string> extends Schema.Codec<LastingIdOf<Name, Prefix>, string> { readonly '~type.make': LastingIdOf<Name, Prefix>; readonly Iso: LastingIdOf<Name, Prefix> }
export type LastingText = string & Lasting & Brand.Brand<'UserText'>
export interface LastingTextSchema extends Schema.Codec<LastingText, string> {}
export type LastingAmount = number & Lasting & Brand.Brand<'Amount'>
export interface LastingAmountSchema extends Schema.Codec<LastingAmount, number> {}
/** Its beginning is part of its type, and after that come only letters and numbers. So whoever makes another one with the same name
 *  and beginning gets the same check, and an address such as `Revenue!C14` never fits. */
export function lastingId<const Name extends string, const Prefix extends `${Letter}_`>(name: Name, prefix: Prefix): LastingIdSchema<Name, Prefix>
export function lastingId(name: string, prefix: string): Schema.Codec<string, string> { return Schema.String.check(Schema.isPattern(new RegExp(`^${prefix}[0-9A-Za-z]+$`), { message: `Not a ${name}` })) }
type Letter = 'a' | 'b' | 'c' | 'd' | 'e' | 'f' | 'g' | 'h' | 'i' | 'j' | 'k' | 'l' | 'm' | 'n' | 'o' | 'p' | 'q' | 'r' | 's' | 't' | 'u' | 'v' | 'w' | 'x' | 'y' | 'z'
function lastingText(): LastingTextSchema
function lastingText(): Schema.Codec<string, string> { return Schema.String }
export const UserText: LastingTextSchema = lastingText()
export type UserText = typeof UserText.Type
function lastingAmount(): LastingAmountSchema
function lastingAmount(): Schema.Codec<number, number> { return Schema.Finite }
export const Amount: LastingAmountSchema = lastingAmount()
export type Amount = typeof Amount.Type
export const ArtifactId = lastingId('ArtifactId', 'a_')
export type ArtifactId = typeof ArtifactId.Type
export const Revision = Schema.Natural.pipe(Schema.brand('Revision'))
export type Revision = typeof Revision.Type
/** What people type, such as `Revenue!C14`, and where something is now, such as row 14. True only until the next edit. */
export const Address = Schema.String.pipe(Schema.brand('Address'))
export type Address = typeof Address.Type
export const Position = Schema.Int.check(Schema.isGreaterThan(0)).pipe(Schema.brand('Position'))
export type Position = typeof Position.Type
/** A kind of counting number with a name, such as the number of a series in a chart. It is no ID, so it cannot be recorded. */
export function counting<const Name extends string>(name: Name): Schema.Codec<number & Brand.Brand<Name>, number>
export function counting(_name: string): Schema.Codec<number, number> { return Schema.Natural }

/** An object that has no fields we do not know. Use it in place of `Schema.Struct`, which drops them in silence. */
export const record = <const Fields extends Schema.Struct.Fields>(fields: Fields): Schema.Struct<Fields> => {
  const known = Schema.Struct(fields), others = Schema.String.check(Schema.makeFilter((key) => !Object.hasOwn(fields, key)))
  return known.rebuild(Schema.StructWithRest(known, [Schema.Record(others, Schema.Never)]).ast)
}
/** A list by name, such as a width for each column. Every name has to fit `name`. The type is written out, so a package that uses it can be built without showing our private marks. */
export function named<Name extends string, Value>(name: Schema.Record.Key & Schema.Codec<Name, string>, value: Schema.Codec<Value, unknown>): Schema.Codec<Readonly<Record<Name, Value>>, unknown>
export function named(name: Schema.Record.Key & Schema.Codec<string, string>, value: Schema.Codec<unknown, unknown>): Schema.Codec<unknown, unknown> {
  const others = Schema.String.check(Schema.makeFilter((text) => !Schema.is(name)(text)))
  return Schema.StructWithRest(Schema.Struct({}), [Schema.Record(name, value), Schema.Record(others, Schema.Never)])
}
/** Reading makes a copy, and does not freeze it. So whatever is recorded goes through here, all the way down. */
function frozen<T>(value: T): T { if (typeof value !== 'object' || value === null || Object.isFrozen(value)) return value
  Object.freeze(value); for (const inside of Object.values(value)) frozen(inside); return value }

export type NonEmpty<T> = readonly [T, ...T[]]
export const nonEmpty = <S extends Schema.Constraint>(item: S) => Schema.TupleWithRest(Schema.Tuple([item]), [item])
/** A list of IDs with something in it, and nothing twice. */
const differ = (list: readonly unknown[]) => new Set(list).size === list.length
export const someOf = <S extends Schema.Codec<string, unknown>>(id: S) => nonEmpty(id).check(Schema.makeFilter((list: readonly unknown[]) => differ(list), { message: 'The same one twice' }))
export function each<T, U>(list: NonEmpty<T>, make: (item: T) => U): NonEmpty<U> { const [first, ...rest] = list; return [make(first), ...rest.map(make)] }

// ---------------------------------------------------------------- what may be recorded
// A recorded edit is replayed for years. It may hold lasting values and fixed words, however deep they sit. An object whose fields nobody named could hold anything, so it is refused.
type Names<T> = Exclude<keyof T, symbol>
/** Something with a name of its own that is not marked as lasting: a position, an address, or a kind that somebody made elsewhere. */
type Branded = { readonly [Key in keyof Brand.Brand<'any'>]: object }
/** A fixed word, and not a pattern such as `R${number}` or a string of any kind. */
type Fixed<T extends string | number> = {} extends Record<T, 1> ? false : true
/** The names in a record are recorded too, so an address is no better there than as a value. */
type LastingKey<T> = T extends string | number ? T extends Lasting ? true : T extends Branded ? false : Fixed<T> : true
type Recordable<T> =
  T extends boolean | null | undefined ? true
  : T extends string | number ? (T extends Lasting ? true : T extends Branded ? false : Fixed<T>)
  : T extends (...args: never[]) => unknown ? false
  : T extends readonly (infer Item)[] ? Recordable<Item>
  : T extends object ? ([Names<T>] extends [never] ? false : { [K in Names<T>]-?: LastingKey<K> extends true ? Recordable<T[K]> : false }[Names<T>])
  : false
type MustBeRecordable<T> = false extends Recordable<T>
  ? { readonly 'A recorded edit cannot hold a position, an address, or a plain string or number. Use an ID, UserText or Amount': never }
  : unknown

// ---------------------------------------------------------------- what a reader may hand out
// A method that gives nothing back can only be there to change something. One that changes something and also gives a value back
// looks like reading, so a test calls every method of a reader and confirms that the saved file is the same afterwards.
type Same<A, B> = (<G>() => G extends A ? 1 : 2) extends (<G>() => G extends B ? 1 : 2) ? true : false
type Changeable<T> =
  T extends string | number | boolean | null | undefined ? false
  : T extends Date | ArrayBuffer | SharedArrayBuffer | WeakMap<WeakKey, unknown> | WeakSet<WeakKey> ? true
  : T extends ReadonlyMap<infer Key, infer Value> ? (T extends Map<Key, Value> ? true : Changeable<Key> | Changeable<Value>)
  : T extends ReadonlySet<infer Item> ? (T extends Set<Item> ? true : Changeable<Item>)
  : T extends PromiseLike<infer Later> ? Changeable<Later>
  : T extends (...args: never[]) => infer Result ? Result extends void ? (undefined extends Result ? ([Result] extends [undefined] ? false : true) : Changeable<Result>) : Changeable<Result>
  : T extends readonly (infer Item)[] ? (T extends unknown[] ? true : Changeable<Item>)
  : T extends object ? ([Names<T>] extends [never] ? true : { [K in Names<T>]: T[K] extends (...args: never[]) => unknown ? Changeable<T[K]>
      : Same<Pick<T, K>, Readonly<Pick<T, K>>> extends true ? Changeable<T[K]> : true }[Names<T>])
  : false
type MustBeReadonly<T> = true extends Changeable<T> ? { readonly 'This must be readonly all the way down, or someone could change the file through it. Use record()': never } : unknown

// ---------------------------------------------------------------- refusals
class Refused<R extends string> { readonly refused: R; readonly message: string; constructor(refused: R, message: string) { this.refused = refused; this.message = message } }
export type Refusal<R extends string> = Refused<R>
/** Each edit names its own reasons, so a new edit never changes a shared list. */
export const refuse = <const R extends string>(refused: R, message: string): Refusal<R> => new Refused(refused, message)
export function neverHappens(value: never): never { throw new Error(`Unhandled case: ${JSON.stringify(value)}`) }

// ---------------------------------------------------------------- places and touches
/** A place that stays true when rows move. Made from an ID, never from an address. */
export type Place = string & Brand.Brand<'Place'>
const Place = Schema.String.pipe(Schema.brand('Place'))
export const placeOf = (id: string & Id): Place => Schema.decodeUnknownSync(Place)(id)
/** Between two rows, where something new can go. */
export type Gap = readonly [Place | 'start', Place | 'end']
/** `meaning` is what makes 5 mean five million dollars in 2026: the unit, the currency, the scale and the headings. */
export type What = 'content' | 'format' | 'existence' | 'meaning'
/** What an edit does to the file, and what has to stay as its author saw it. */
export type Touch =
  | { readonly writes: Place; readonly what: What }
  /** The edit is right only as long as nobody else changes this. Two edits that use the same thing never clash. */
  | { readonly uses: Place; readonly what: What }
  | { readonly opens: Gap }
  /** A formula that now adds up one more number, or one fewer. Two people who each do that may have added the same thing twice. */
  | { readonly joins: Place }
/** The one conflict rule, for every artifact type. A type only says which places overlap. */
export function clash(a: Touch, b: Touch, overlap: (a: Place | Gap, b: Place) => boolean): boolean {
  if ('joins' in a) return 'joins' in b ? a.joins === b.joins : 'writes' in b && (b.what === 'content' || b.what === 'existence') && overlap(b.writes, a.joins)      // someone has just changed or removed the total itself
  if ('joins' in b) return clash(b, a, overlap)
  if ('opens' in a) return 'uses' in b && b.what === 'existence' && overlap(a.opens, b.uses)      // a new row inside a range that someone has just added up
  if ('opens' in b) return clash(b, a, overlap)
  if ('uses' in a) return 'writes' in b && clash(b, a, overlap)
  const other = 'uses' in b ? b.uses : b.writes
  return (a.what === b.what || a.what === 'existence' || 'writes' in b && b.what === 'existence') && overlap(a.writes, other)
}

// ---------------------------------------------------------------- edits
/** Made only by `undoWith`, from an edit and exactly what that edit records. */
class UndoStep<Writer> { readonly #recorded: unknown; readonly needs?: (file: Writer) => void; readonly edit: string
  constructor(edit: string, recorded: unknown) { this.edit = edit; this.#recorded = recorded }
  get recorded(): unknown { return this.#recorded } }
/** `Writer` says which files it can be applied to, so a spreadsheet edit cannot be undone with a slide edit. */
export type Undo<Writer> = UndoStep<Writer>
/** Made only by an edit's own checks, inside the save. `run` checks once more and then changes the file, so there is no way to apply an edit that was not checked. */
class PreparedEdit<Writer> { readonly #recorded: unknown; readonly edit: string; readonly touches: NonEmpty<Touch>; readonly run: (file: Writer) => Undo<Writer> | Refusal<string>
  constructor(edit: string, recorded: unknown, touches: NonEmpty<Touch>, run: (file: Writer) => Undo<Writer> | Refusal<string>) { this.edit = edit; this.#recorded = recorded; this.touches = touches; this.run = run }
  get recorded(): unknown { return this.#recorded } }
export type Prepared<Writer> = PreparedEdit<Writer>
/** What `resolve` may use besides the file: new IDs, and linked values the server has already fetched and checked. */
export type Linked = { readonly kind: 'number'; readonly number: Amount } | { readonly kind: 'text'; readonly text: UserText } | { readonly kind: 'table'; readonly rows: NonEmpty<NonEmpty<Amount | UserText>> }
export interface Context { readonly ids: { readonly next: () => string }; readonly linked: (source: Address) => Linked | undefined }

export interface EditDefinition<Reader, Writer extends Reader, Name extends string, Input, Stored, Reason extends string> {
  readonly name: Name
  /** Raised when the recorded shape changes. Old shapes keep a converter. */
  readonly version: number
  readonly role: 'commenter' | 'editor'
  readonly input: Schema.Codec<Input, unknown>
  readonly stored: Schema.Codec<Stored, unknown> & MustBeRecordable<Stored> & MustBeReadonly<Stored>
  /** Every special reason to refuse. Each one needs a case in the tests. */
  readonly refuses: readonly Reason[]
  /** Turns what was asked into permanent IDs. Can read, cannot change anything. Whether the file allows it is for `check` to say. */
  readonly resolve: (state: Reader, input: Input, context: Context) => Stored | Refusal<'invalid'>
  /** Every reason to say no, checked before anything changes. */
  readonly check: (state: Reader, edit: Stored) => Refusal<NoInfer<Reason>> | undefined
  /** Never empty. An edit that affects nothing would be invisible to locks and conflicts. */
  readonly touches: (state: Reader, edit: Stored) => NonEmpty<Touch>
  /** The only place that can change a file. It has no way to refuse. */
  readonly apply: (state: Writer, edit: Stored) => Undo<Writer>
  readonly example: NoInfer<Input>
}

const types: unique symbol = Symbol('types')
/** What every edit has, whatever it records. Lists of many edits hold these. */
class Step<Reader, Writer> {
  readonly name: string; readonly version: number
  /** Judges something recorded earlier against the file as it is now. Undo, redo and merging start here, so none of them can skip a check. */
  readonly confirm: (state: Reader, recorded: unknown) => Prepared<Writer> | Refusal<string>
  readonly #replay: (file: Writer, recorded: unknown) => Undo<Writer>; readonly #own: (recorded: unknown) => unknown
  constructor(name: string, version: number, confirm: (state: Reader, recorded: unknown) => Prepared<Writer> | Refusal<string>, again: (file: Writer, recorded: unknown) => Undo<Writer>, own: (recorded: unknown) => unknown) { this.name = name; this.version = version; this.confirm = confirm; this.#replay = again; this.#own = own }
  /** A copy that nobody can change, in the shape that this edit records. Whoever made the original may go on changing it. */
  static own(step: Step<never, never>, recorded: unknown): unknown { return step.#own(recorded) }
  /** Plays back a change that was accepted long ago. It is not checked again, because today's checks may be stricter. Only the code that opens a file may import this (lint). */
  static replay<File>(step: { readonly confirm: (state: never, recorded: unknown) => Prepared<File> | Refusal<string> } & Step<never, File>, file: File, recorded: unknown): Undo<File> { return step.#replay(file, recorded) }
}
export const replay = Step.replay
/** A finished edit. It knows what it records in both directions, so it cannot be passed on as an edit that records anything at all. */
class FinishedEdit<Reader, Writer, Name extends string, Input, Stored> extends Step<Reader, Writer> {
  declare readonly name: Name
  declare readonly [types]: { readonly input: Input; readonly stored: (value: Stored) => Stored }
  readonly role: 'commenter' | 'editor'; readonly refuses: readonly string[]
  /** Takes raw data from outside, and gives back something safe to record. */
  readonly prepare: (state: Reader, raw: unknown, context: Context) => Prepared<Writer> | Refusal<string>
  constructor(step: Parts<Reader, Writer>, role: 'commenter' | 'editor', refuses: readonly string[], prepare: (state: Reader, raw: unknown, context: Context) => Prepared<Writer> | Refusal<string>) { super(...step); this.role = role; this.refuses = refuses; this.prepare = prepare }
}
/** Puts something back. Only an undo can use it. It has no input and no role, so nobody outside can ask for it, and it cannot be listed as an edit. */
class FinishedInverse<Reader, Writer, Name extends string, Stored> extends Step<Reader, Writer> { declare readonly name: Name; declare readonly [types]: { readonly stored: (value: Stored) => Stored } }
type Parts<Reader, Writer> = ConstructorParameters<typeof Step<Reader, Writer>>
export type Edit<Reader, Writer extends Reader, Name extends string, Input, Stored> = FinishedEdit<Reader, Writer, Name, Input, Stored>
export type Inverse<Reader, Writer extends Reader, Name extends string, Stored> = FinishedInverse<Reader, Writer, Name, Stored>
/** An edit among others. It no longer says what it records, so nothing can be undone with it by accident. */
type Listed<Reader, Writer> = Step<Reader, Writer> & Pick<FinishedEdit<Reader, Writer, string, unknown, unknown>, 'role' | 'refuses' | 'prepare'>
export type InputOf<E> = E extends { readonly [types]: { readonly input: infer I } } ? I : never

type Judged<Reader, Writer extends Reader, Name extends string, Stored, Reason extends string> = Pick<EditDefinition<Reader, Writer, Name, never, Stored, Reason>, 'name' | 'version' | 'stored' | 'refuses' | 'check' | 'touches' | 'apply'>
function parts<Reader, Writer extends Reader, Name extends string, Stored, Reason extends string>(d: Judged<Reader, Writer, Name, Stored, Reason>): Parts<Reader, Writer> {
  const confirm = (state: Reader, recorded: unknown): Prepared<Writer> | Refusal<string> => {
    const stored = Schema.decodeUnknownResult(d.stored)(recorded)
    if (Result.isFailure(stored)) return refuse('invalid', stored.failure.message)
    const said = frozen(stored.success)
    return d.check(state, said) ?? new PreparedEdit(d.name, said, d.touches(state, said), (file) => d.check(file, said) ?? d.apply(file, said))
  }
  const own = (recorded: unknown): Stored => frozen(Schema.decodeUnknownSync(d.stored)(recorded))
  return [d.name, d.version, confirm, (file, recorded) => d.apply(file, own(recorded)), own]
}
export function defineEdit<Reader, Writer extends Reader>() {
  return <const Name extends string, Input, Stored, const Reason extends string = never>(
    d: EditDefinition<Reader, Writer, Name, Input, Stored, Reason>,
  ): Edit<Reader, Writer, Name, Input, Stored> => {
    const step = parts<Reader, Writer, Name, Stored, Reason>(d), [, , confirm] = step
    return new FinishedEdit(step, d.role, d.refuses, (state, raw, context) => {
      const input = Schema.decodeUnknownResult(d.input)(raw)
      if (Result.isFailure(input)) return refuse('invalid', input.failure.message)
      const resolved = d.resolve(state, frozen(input.success), context)
      return resolved instanceof Refused ? resolved : confirm(state, resolved)      // checked before it is judged, recorded or applied
    })
  }
}
export const defineInverse = <Reader, Writer extends Reader>() => <const Name extends string, Stored, const Reason extends string = never>(d: Judged<Reader, Writer, Name, Stored, Reason>): Inverse<Reader, Writer, Name, Stored> => new FinishedInverse(...parts<Reader, Writer, Name, Stored, Reason>(d))
export const undoWith = <Writer, Stored>(edit: Step<never, Writer> & { readonly [types]: { readonly stored: (value: Stored) => Stored } }, recorded: 0 extends 1 & Stored ? never : NoInfer<Stored>): Undo<Writer> => new UndoStep(edit.name, Step.own(edit, recorded))

// ---------------------------------------------------------------- artifact types
interface TypeDefinition<Name extends string, Reader, Writer extends Reader, Edits extends readonly Listed<Reader, Writer>[]> {
  readonly name: Name
  readonly edits: Edits
  /** What undo needs besides the edits. Never offered to anyone. */
  readonly inverses: readonly Step<Reader, Writer>[]
  /** Our own saved form. Office files are a separate part, because a later type such as Sites has none. */
  readonly open: (snapshot: Uint8Array) => Writer
  readonly save: (state: Reader) => Uint8Array
  /** Only the type knows whether two places overlap, because rows have an order. */
  readonly overlaps: (state: Reader, a: Place | Gap, b: Place) => boolean
}
/** What the rest of the code sees. Opening a file gives a reader. The writer stays inside `core`. */
export interface ArtifactType<Name extends string, Reader, Edits> {
  readonly name: Name
  readonly edits: Edits
  readonly open: (snapshot: Uint8Array) => Reader
  readonly save: (state: Reader) => Uint8Array
  readonly overlaps: (state: Reader, a: Place | Gap, b: Place) => boolean
}
export const defineType = <Reader, Writer extends Reader>() =>
  <const Name extends string, const Edits extends readonly Listed<Reader, Writer>[]>(
    t: TypeDefinition<Name, Reader, Writer, Edits> & MustBeReadonly<Reader>): ArtifactType<Name, Reader, Edits> => t

// eslint-disable-next-line -- the one place that must accept every artifact type
export type AnyType = ArtifactType<string, any, readonly any[]>
export type EditRequest<T extends AnyType> = T['edits'][number] extends infer E
  ? E extends { readonly name: infer N } ? { readonly edit: N } & InputOf<E> : never : never
/** A file that has been opened as one type. The server has confirmed that it is that type. */
export interface OpenFile<T extends AnyType> { readonly edit: (base: Revision, edits: NonEmpty<EditRequest<T>>) => void }
/** Listed by name, so two types cannot share one, and each must be listed under its own. */
// oxlint-disable-next-line typescript/no-explicit-any -- files read and write their own types, and only `any` accepts them all
type Named<Types> = { readonly [Name in keyof Types]: ArtifactType<Name & string, any, readonly any[]> }
type FileOf<Types, Name extends keyof Types> = Name extends keyof Types ? Types[Name] extends infer T extends AnyType ? OpenFile<T> : never : never
export declare function createOffice<const Types extends Named<Types>>(options: { types: Types }): {
  open<const Name extends keyof Types>(type: Name, id: ArtifactId): Promise<FileOf<Types, Name> | undefined>
}
