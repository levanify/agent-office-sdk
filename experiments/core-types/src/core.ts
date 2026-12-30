// What every artifact type shares. Knows nothing about sheets, decks or documents.
import { z } from 'zod'

// ---------------------------------------------------------------- named values
// The only way to get one is to parse it, so a RowId is always a real row ID.
// `lasting` marks what means the same thing for years: IDs, and content that people typed.
// The marks are private to this file, so nothing else can be dressed up as lasting.
const lasting: unique symbol = Symbol('lasting')
const permanent: unique symbol = Symbol('permanent')
type Lasting = z.core.$brand<typeof lasting>
type Id = Lasting & z.core.$brand<typeof permanent>
/** These have names that a package can write down when it is built. The marks inside stay private to this file. */
export type LastingIdOf<Name extends string, Prefix extends string> = `${Prefix}${string}` & Id & z.core.$brand<Name>
export interface LastingIdSchema<Name extends string, Prefix extends string> extends z.ZodType<LastingIdOf<Name, Prefix>, string> {}
export type LastingText = string & Lasting & z.core.$brand<'UserText'>
export interface LastingTextSchema extends z.ZodType<LastingText, string> {}
export type LastingAmount = number & Lasting & z.core.$brand<'Amount'>
export interface LastingAmountSchema extends z.ZodType<LastingAmount, number> {}
/** Its beginning is part of its type, and after that come only letters and numbers. So whoever makes another one with the same name
 *  and beginning gets the same check, and an address such as `Revenue!C14` never fits. */
export function lastingId<const Name extends string, const Prefix extends `${Letter}_`>(name: Name, prefix: Prefix): LastingIdSchema<Name, Prefix>
export function lastingId(name: string, prefix: string): z.ZodType<string, string> { return z.string().regex(new RegExp(`^${prefix}[0-9A-Za-z]+$`), `Not a ${name}`) }
type Letter = 'a' | 'b' | 'c' | 'd' | 'e' | 'f' | 'g' | 'h' | 'i' | 'j' | 'k' | 'l' | 'm' | 'n' | 'o' | 'p' | 'q' | 'r' | 's' | 't' | 'u' | 'v' | 'w' | 'x' | 'y' | 'z'
function lastingText(): LastingTextSchema
function lastingText(): z.ZodType<string, string> { return z.string() }
export const UserText: LastingTextSchema = lastingText()
export type UserText = z.infer<typeof UserText>
function lastingAmount(): LastingAmountSchema
function lastingAmount(): z.ZodType<number, number> { return z.number() }
export const Amount: LastingAmountSchema = lastingAmount()
export type Amount = z.infer<typeof Amount>
export const ArtifactId = lastingId('ArtifactId', 'a_')
export type ArtifactId = z.infer<typeof ArtifactId>
export const Revision = z.number().int().nonnegative().brand<'Revision'>()
export type Revision = z.infer<typeof Revision>
/** What people type, such as `Revenue!C14`, and where something is now, such as row 14. True only until the next edit. */
export const Address = z.string().brand<'Address'>()
export type Address = z.infer<typeof Address>
export const Position = z.number().int().positive().brand<'Position'>()
export type Position = z.infer<typeof Position>
/** A kind of counting number with a name, such as the number of a series in a chart. It is no ID, so it cannot be recorded. */
export const counting = <const Name extends string>(_name: Name) => z.number().int().nonnegative().brand<Name>()

/** An object that nobody can change after it is read, and that has no fields we do not know. Use it in place of `z.object`. */
export const record = <const Shape extends z.core.$ZodLooseShape>(shape: Shape) => z.strictObject(shape).readonly()

export type NonEmpty<T> = readonly [T, ...T[]]
export const nonEmpty = <S extends z.ZodType>(item: S) => z.tuple([item], item).readonly()
/** A list of IDs with something in it, and nothing twice. */
const differ = (list: readonly unknown[]) => new Set(list).size === list.length
export const someOf = <S extends z.ZodType<string>>(id: S) => z.tuple([id], id).refine((list) => Array.isArray(list) && differ(list), 'The same one twice').readonly()
export function each<T, U>(list: NonEmpty<T>, make: (item: T) => U): NonEmpty<U> { const [first, ...rest] = list; return [make(first), ...rest.map(make)] }

// ---------------------------------------------------------------- what may be recorded
// A recorded edit is replayed for years. It may hold lasting values and fixed words, however deep they sit. An object whose fields nobody named could hold anything, so it is refused.
type Names<T> = Exclude<keyof T, symbol>
/** A fixed word, and not a pattern such as `R${number}` or a string of any kind. */
type Fixed<T extends string | number> = {} extends Record<T, 1> ? false : true
/** The names in a record are recorded too, so an address is no better there than as a value. */
type LastingKey<T> = T extends string | number ? T extends Lasting ? true : T extends z.core.$brand ? false : Fixed<T> : true
type Recordable<T> =
  T extends boolean | null | undefined ? true
  : T extends string | number ? (T extends Lasting ? true : T extends z.core.$brand ? false : Fixed<T>)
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
type MustBeReadonly<T> = true extends Changeable<T> ? { readonly 'This must be readonly all the way down, or someone could change the file through it. Use record() and .readonly()': never } : unknown

// ---------------------------------------------------------------- refusals
class Refused<R extends string> { readonly refused: R; readonly message: string; constructor(refused: R, message: string) { this.refused = refused; this.message = message } }
export type Refusal<R extends string> = Refused<R>
/** Each edit names its own reasons, so a new edit never changes a shared list. */
export const refuse = <const R extends string>(refused: R, message: string): Refusal<R> => new Refused(refused, message)
export function neverHappens(value: never): never { throw new Error(`Unhandled case: ${JSON.stringify(value)}`) }

// ---------------------------------------------------------------- places and touches
/** A place that stays true when rows move. Made from an ID, never from an address. */
export type Place = string & z.core.$brand<'Place'>
const Place = z.string().brand<'Place'>()
export const placeOf = (id: string & Id): Place => Place.parse(id)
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
  readonly input: z.ZodType<Input>
  readonly stored: z.ZodType<Stored> & MustBeRecordable<Stored> & MustBeReadonly<Stored>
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
    const stored = d.stored.safeParse(recorded)
    if (!stored.success) return refuse('invalid', stored.error.message)
    return d.check(state, stored.data) ?? new PreparedEdit(d.name, stored.data, d.touches(state, stored.data), (file) => d.check(file, stored.data) ?? d.apply(file, stored.data))
  }
  return [d.name, d.version, confirm, (file, recorded) => d.apply(file, d.stored.parse(recorded)), (recorded) => d.stored.parse(recorded)]
}
export function defineEdit<Reader, Writer extends Reader>() {
  return <const Name extends string, Input, Stored, const Reason extends string = never>(
    d: EditDefinition<Reader, Writer, Name, Input, Stored, Reason>,
  ): Edit<Reader, Writer, Name, Input, Stored> => {
    const step = parts<Reader, Writer, Name, Stored, Reason>(d), [, , confirm] = step
    return new FinishedEdit(step, d.role, d.refuses, (state, raw, context) => {
      const input = d.input.safeParse(raw)
      if (!input.success) return refuse('invalid', input.error.message)
      const resolved = d.resolve(state, input.data, context)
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
