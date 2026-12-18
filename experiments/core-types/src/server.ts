// Access is a file you hold, already opened with one role. There is no proof to pass around, so none can be reused,
// copied or pointed at another file. These are classes with private parts, so a look-alike object is not accepted, and with
// private constructors, so only the store makes them. One of them is never handed to another: copying names the file again.
import { z } from 'zod'
import { ArtifactId, Revision, lastingId, record, type NonEmpty } from './core.ts'

export type Role = 'viewer' | 'commenter' | 'editor' | 'owner'
/** One piece of work, such as one question to an agent. The server makes it, for one person in one app. Reads and writes both belong to one, and undoing it closes it. */
export const RequestId = lastingId('RequestId', 'q_')
export type RequestId = z.infer<typeof RequestId>
export const ChangeId = lastingId('ChangeId', 'h_')
export type ChangeId = z.infer<typeof ChangeId>
/** What someone was shown: which place, at which revision, for which role, with its values, formulas, headings, units, rows and sources. Signed by the server, and good only for the person it was shown to. */
export const Seen = z.string().brand<'Seen'>()
export type Seen = z.infer<typeof Seen>
/** Content with everything this role may not see already taken out. Made only by the store. */
export declare class Screened<R extends Role> { private constructor(); readonly #for: R; readonly seen: Seen; /** A copy. Changing it changes nothing. */ read(): Uint8Array }
export declare class ReadableFile<R extends Role> {
  private constructor()
  readonly #role: R
  readonly can: 'read'
  now(): Promise<Screened<R>>
  /** Old versions may hold what was removed before sharing, so only editors and owners can open them. */
  readonly at: R extends 'editor' | 'owner' ? (revision: Revision) => Promise<Screened<R>> : undefined
  /** Sends what changes to the person who opened it, as their own role sees it. It takes nothing, so nothing can be sent to the wrong person. */
  follow(): void
}
/** An edit as it arrives from outside. Nothing has been checked yet. */
export interface RawEdit { readonly edit: string; readonly [field: string]: unknown }
/** Holds a readable file, and is not one. So code that was given only a readable file has nothing to turn into this. */
export declare class WritableFile<R extends 'commenter' | 'editor' | 'owner'> {
  private constructor()
  readonly #role: R
  readonly can: 'write'
  readonly reading: ReadableFile<R>
  /** Takes requests, never prepared edits. The save itself finds the file's type, runs each edit's checks and role,
   *  and reads again what the author relied on, to confirm that it is still the same. No other code can do part of that job.
   *  It relies on everything that its request has read. `only` makes that shorter, and never leaves out a source that an edit itself names. */
  change(base: Revision, edits: NonEmpty<RawEdit>, only?: NonEmpty<Seen>): Promise<Revision>
}
type Opened = { readonly viewer: ReadableFile<'viewer'>; readonly commenter: WritableFile<'commenter'>; readonly editor: WritableFile<'editor'>; readonly owner: WritableFile<'owner'> }
/** Who is working, for which organisation, in which app and on which request. Made once for each call, from the key of a session. The database looks up whose key it is, so our server names neither the person nor the organisation, and cannot name the wrong one. */
export declare class SignedIn { private constructor(); readonly #person: string; readonly #organisation: string; readonly #app: string; readonly request: RequestId }
/** A role held in a variable gives a file that might only be readable, so it must be narrowed before writing. */
export declare function open<const R extends Role>(who: SignedIn, id: ArtifactId, role: R): Promise<Opened[R] | undefined>

/** Everything one person may see, for actions that are not about one file. What they may not see is not in it, and is not counted. */
export declare class Visible { private constructor(); readonly #person: string; search(words: string): Promise<readonly { readonly id: ArtifactId; readonly title: string }[]> }
/** A workspace or folder where this person may make things. */
export declare class OpenPlace { private constructor(); readonly #person: string; create(type: string, title: string): Promise<ArtifactId>
  /** Takes the original's ID, and not an open file. So the store opens it itself, with the role of the person who asks, and copies only what they may see. If someone who can open this place cannot open the original, a person has to say yes first. */
  copy(from: ArtifactId, title: string): Promise<{ readonly status: 'done'; readonly id: ArtifactId } | { readonly status: 'waiting_for_approval'; readonly approvalUrl: string }>
  /** An address that takes one file of this size, once, from this person. */
  receive(name: string, size: number): Promise<string> }

/** What a person approved, and nothing else. The store made it from the approval page's record: this file, this request, once. */
export declare class ApprovedDelete { private constructor(); readonly #made: true; run(): Promise<void> }
export declare class ApprovedShare { private constructor(); readonly #made: true; run(): Promise<void> }
/** Takes back some changes, or all of one request in every file. It closes the request, holds each of its files, and saves once. The store checks the role for each edit, and asks a person if a file would go to the bin. */
export declare class TakesBack { private constructor(); readonly #person: string; run(of: NonEmpty<ChangeId> | RequestId): Promise<{ readonly status: 'done'; readonly change: ChangeId } | { readonly status: 'to_review'; readonly reviewUrl: string } | { readonly status: 'waiting_for_approval'; readonly approvalUrl: string }> }
/** One open question, for the person who may answer it. It exists only in a session that a person signed in to. */
export declare class Question { private constructor(); readonly #person: string; readonly choices: NonEmpty<string>; answer(choice: string): Promise<void> }
type Approved = { readonly delete: ApprovedDelete; readonly share: ApprovedShare }

// ---------------------------------------------------------------- actions
export interface Described<I, O> { readonly title: string; readonly input: z.ZodType<I>; readonly output: z.ZodType<O> }
export interface Reads<R extends Role, I, O> extends Described<I, O> { readonly kind: 'reads'; readonly role: R }
/** One action that shows different parts of a file. A viewer may see the content, and only an editor the history. So each part has its own role, its own answer and its own handler, which gets the file opened for that role. */
export interface Part<R extends Role, O> { readonly role: R; readonly output: z.ZodType<O> }
export interface ReadsParts<I, P extends Readonly<Record<string, Part<Role, unknown>>>> { readonly kind: 'reads_parts'; readonly title: string; readonly input: z.ZodType<I>; readonly parts: P }
export interface Writes<R extends 'commenter' | 'editor' | 'owner', I, O> extends Described<I, O> { readonly kind: 'writes'; readonly role: R }
/** Looks across files, or makes a new one. Neither is about a file that exists already. */
export interface Finds<I, O> extends Described<I, O> { readonly kind: 'finds' }
export interface Makes<I, O> extends Described<I, O> { readonly kind: 'makes' }
/** May reach several files, so it names none. */
export interface Undoes<I, O> extends Described<I, O> { readonly kind: 'undoes' }
/** Never offered to an agent. */
export interface PersonOnly<I, O> extends Described<I, O> { readonly kind: 'person_only' }
/** Only an owner may do these, and a person must say yes first. */
export interface NeedsPerson<I, O> extends Described<I, O> { readonly kind: 'needs_person'; readonly role: 'owner' }
type Target = { readonly id: ArtifactId }
export const reads = <const R extends Role, I extends Target, O>(a: Omit<Reads<R, I, O>, 'kind'>): Reads<R, I, O> => ({ ...a, kind: 'reads' })
export const part = <const R extends Role, O>(role: R, output: z.ZodType<O>): Part<R, O> => ({ role, output })
export const readsParts = <I extends Target, const P extends Readonly<Record<string, Part<Role, unknown>>>>(a: Omit<ReadsParts<I, P>, 'kind'>): ReadsParts<I, P> => ({ ...a, kind: 'reads_parts' })
export const writes = <const R extends 'commenter' | 'editor' | 'owner', I extends Target, O>(a: Omit<Writes<R, I, O>, 'kind'>): Writes<R, I, O> => ({ ...a, kind: 'writes' })
export const finds = <I, O>(a: Omit<Finds<I, O>, 'kind'>): Finds<I, O> => ({ ...a, kind: 'finds' })
export const makes = <I, O>(a: Omit<Makes<I, O>, 'kind'>): Makes<I, O> => ({ ...a, kind: 'makes' })
export const undoes = <I, O>(a: Omit<Undoes<I, O>, 'kind'>): Undoes<I, O> => ({ ...a, kind: 'undoes' })
export const personOnly = <I, O>(a: Omit<PersonOnly<I, O>, 'kind'>): PersonOnly<I, O> => ({ ...a, kind: 'person_only' })
export const needsPerson = <I extends Target, O>(a: Omit<NeedsPerson<I, O>, 'kind' | 'role'>): NeedsPerson<I, O> => ({ ...a, kind: 'needs_person', role: 'owner' })

const target = record({ id: ArtifactId }), done = record({ done: z.literal(true) }), waiting = record({ status: z.literal('waiting_for_approval'), approvalUrl: z.string() }), listOf = <T extends z.ZodType>(item: T) => z.array(item).readonly()
export const actions = {
  search: finds({ title: 'Search', input: record({ query: z.string() }), output: record({ results: z.array(record({ id: ArtifactId, title: z.string() })).readonly() }) }),
  create: makes({ title: 'Create', input: record({ type: z.string(), title: z.string(), from: ArtifactId.optional() }), output: z.union([record({ status: z.literal('done'), id: ArtifactId }), waiting]) }),
  upload: makes({ title: 'Upload', input: record({ name: z.string(), size: z.number() }), output: record({ url: z.string() }) }),
  undo: undoes({ title: 'Undo', input: record({ of: z.union([z.tuple([ChangeId], ChangeId).readonly(), RequestId]) }), output: z.union([record({ status: z.literal('done'), change: ChangeId }), record({ status: z.literal('to_review'), reviewUrl: z.string() }), waiting]) }),
  decide: personOnly({ title: 'Decide', input: record({ item: z.string(), choice: z.string() }), output: done }),
  open: reads({ title: 'Open', role: 'viewer', input: target, output: record({ url: z.string() }) }),
  fetch: readsParts({ title: 'Read', input: record({ id: ArtifactId, revision: Revision.optional() }), parts: {
    content: part('viewer', record({ content: z.string() })),
    comments: part('commenter', record({ comments: listOf(z.string()) })),
    history: part('editor', record({ changes: listOf(ChangeId) })),
    older: part('editor', record({ content: z.string() })),
  } }),
  edit: writes({ title: 'Edit', role: 'commenter', input: record({ id: ArtifactId, base: Revision }), output: record({ revision: Revision }) }),
  delete: needsPerson({ title: 'Delete', input: target, output: done }),
  share: needsPerson({ title: 'Share', input: target, output: done }),
}
type Actions = typeof actions
/** One handler for each action. The server opens the file with the action's own role first, so a handler cannot forget to, or ask for more. */
export type Handlers = { readonly [N in keyof Actions]:
  Actions[N] extends NeedsPerson<infer _I, infer O> ? (approved: N extends keyof Approved ? Approved[N] : never) => Promise<O>
  : Actions[N] extends Writes<infer R, infer I, infer O> ? (input: I, file: WritableFile<R>) => Promise<O>
  : Actions[N] extends Reads<infer R, infer I, infer O> ? (input: I, file: ReadableFile<R>) => Promise<O>
  : Actions[N] extends ReadsParts<infer I, infer P> ? { readonly [K in keyof P]: P[K] extends Part<infer R, infer O> ? (input: I, file: ReadableFile<R>) => Promise<O> : never }
  : Actions[N] extends Undoes<infer I, infer O> ? (input: I, back: TakesBack) => Promise<O>
  : Actions[N] extends PersonOnly<infer I, infer O> ? (input: I, question: Question) => Promise<O>
  : Actions[N] extends Finds<infer I, infer O> ? (input: I, visible: Visible) => Promise<O>
  : Actions[N] extends Makes<infer I, infer O> ? (input: I, place: OpenPlace) => Promise<O>
  : never }
/** What an agent is offered. The type leaves out what only a person may do, so listing it here does not compile. */
export type ForAgents = { readonly [N in keyof Actions as Actions[N] extends PersonOnly<infer _I, infer _O> ? never : N]: true }
export const forAgents: ForAgents = { search: true, create: true, upload: true, undo: true, open: true, fetch: true, edit: true, delete: true, share: true }
