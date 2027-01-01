import { readJson } from './calls.ts'
import type { Connection } from './connection.ts'
import type { Extension, Library } from './library.ts'
import type { Papers } from './papers.ts'
import { publishedCalls, publishedPages, publishedWire } from './published-calls.ts'
import { asPromise, publishedResource, publishedShelf } from './published-lists.ts'
import type { Session } from './session.ts'

const publishedSession = (session: Session) => ({
  view: session.view,
  subscribe: session.subscribe,
  get me() {
    return session.me
  },
  who: asPromise(() => session.who),
  again: asPromise(() => session.again),
  look: asPromise(() => session.look),
  ended: session.ended,
  workIn: asPromise(session.workIn),
  signOut: asPromise(() => session.signOut),
})
const publishedLibrary = <E extends Extension>(library: Library<E>) => ({
  known: library.known,
  order: library.order,
  workspaces: publishedResource(library.workspaces),
  inside: publishedShelf(library.inside),
  bin: publishedResource(library.bin),
  shared: publishedResource(library.shared),
  found: publishedShelf(library.found),
  path: publishedShelf(library.path),
  entry: library.entry,
  workspaceOf: library.workspaceOf,
  learn: library.learn,
  refresh: asPromise(() => library.refresh),
  changedIn: asPromise(library.changedIn),
  create: asPromise(library.create),
  upload: asPromise(library.upload),
  copy: asPromise(library.copy),
  rename: asPromise(library.rename),
  move: asPromise(library.move),
  moveToWorkspace: asPromise(library.moveToWorkspace),
  remove: asPromise(library.remove),
  bringBack: asPromise(library.bringBack),
})
const publishedPapers = (papers: Papers) => ({
  history: publishedShelf(papers.history),
  draft: publishedShelf(papers.draft),
  comparison: publishedShelf(papers.comparison),
  inDraft: publishedShelf(papers.inDraft),
  held: publishedShelf(papers.held),
  outline: publishedShelf(papers.outline),
  content: publishedShelf(papers.content),
  forget: papers.forget,
  restore: asPromise(papers.restore),
  undo: asPromise(papers.undo),
  download: asPromise(papers.download),
  stillHold: asPromise(papers.stillHold),
  decide: asPromise(papers.decide),
  letAgentDecide: asPromise(papers.letAgentDecide),
  followAgent: asPromise(() => papers.followAgent),
  merge: asPromise(papers.merge),
})

export function publishedConnection<E extends Extension>(connection: Connection<E>) {
  const calls = publishedCalls(connection.calls, readJson)
  return {
    calls,
    wire: publishedWire(connection.wire, calls),
    pages: publishedPages(connection.pages),
    session: publishedSession(connection.session),
    library: publishedLibrary(connection.library),
    papers: publishedPapers(connection.papers),
    people: publishedResource(connection.people),
    planAndUse: publishedResource(connection.planAndUse),
    connecting: publishedResource(connection.connecting),
    places: publishedResource(connection.places),
    ownerless: publishedResource(connection.ownerless),
    sources: publishedShelf(connection.sources),
    access: publishedShelf(connection.access),
    approvals: publishedShelf(connection.approvals),
    toApprove: connection.toApprove,
    sayings: connection.sayings,
    leaving: connection.leaving,
    kept: connection.kept,
    say: connection.say,
    file: connection.file,
    arrive: connection.arrive,
    offered: connection.offered,
    again: connection.again,
    prepare: connection.prepare,
    handOver: connection.handOver,
    finished: asPromise(connection.finished),
    leave: connection.leave,
    stay: connection.stay,
    leaveAnyway: connection.leaveAnyway,
    revisionOf: connection.revisionOf,
    isUnsaved: connection.isUnsaved,
    forgetKept: connection.forgetKept,
    follow: connection.follow,
    takeBack: asPromise(connection.takeBack),
    toReview: connection.toReview,
    answered: connection.answered,
    share: asPromise(connection.share),
    decide: asPromise(connection.decide),
    signedInAgain: connection.signedInAgain,
    wake: connection.wake,
    rest: connection.rest,
    workIn: asPromise(connection.workIn),
    signOut: asPromise(() => connection.signOut),
    renew: connection.renew,
  }
}
export type PublishedConnection<E extends Extension = never> = ReturnType<typeof publishedConnection<E>>
