import type { FileKind } from '@office/core'
import { screenAt } from './addresses.ts'
import { Lifetime, type Kept } from '@office/draw/editor'
import { Calls, type InputOf } from './calls.ts'
import type { Door } from './door.ts'
import { Failure, report } from './failure.ts'
import { Following, type ToApprove } from './following.ts'
import { Library, type Extension, outcomeOf, type Outcome } from './library.ts'
import type { Office } from './office.ts'
import { LibraryLine } from './library-line.ts'
import { lockedCopy } from './locked-files.ts'
import { Papers } from './papers.ts'
import {
  PersonPages,
  type Access,
  type ApprovalShown,
  type Connecting,
  type Me,
  type Ownerless,
  type People,
  type Place,
  type PlanAndUse,
} from './person-pages.ts'
import { Scope, type Resource, type Shelf } from './resource.ts'
import { Sayings, type Saying, type WaysBack } from './sayings.ts'
import { Session } from './session.ts'
import type { Store } from './store.ts'
import { Wire, type SourceFile } from './wire.ts'

import { OpenFiles, type Openers } from './open-files.ts'
export type { OpenParts, Opened, OpenerOf, Openers, FileState } from './open-files.ts'
export type { ToApprove } from './following.ts'
export type { Saying } from './sayings.ts'

export type TakenBack = 'done' | 'needs_review' | 'left'
export interface Leaving {
  readonly id: string
  readonly title: string
  readonly why: string
}
const keyOf = ({ person, organisation }: Me): string => `${person.id} ${organisation.id}`
function fileOf({ settings, view }: Office): string | undefined {
  const { screen } = view()
  return settings.signIn !== undefined
    ? undefined
    : screen.at === 'file'
      ? screen.id
      : screen.at === 'review'
        ? screen.file
        : undefined
}
const everySoOften = 20_000
const lookAgainAfter = 120_000
const whileAgentDecides = 3_000
const beforeGoing = 1_500

export class Connection<E extends Extension = never> {
  static forWorkspace<T extends Extension>(connection: Connection<T>) {
    return {
      calls: connection.calls,
      wire: connection.wire,
      pages: connection.pages,
      session: connection.session,
      papers: connection.papers,
      lockedCopy: (url: string, password: string) => lockedCopy(connection.calls, url, password),
      people: connection.people,
      planAndUse: connection.planAndUse,
      connecting: connection.connecting,
      places: connection.places,
      ownerless: connection.ownerless,
      sources: connection.sources,
      access: connection.access,
      approvals: connection.approvals,
      toApprove: connection.toApprove,
      sayings: connection.sayings,
      leaving: connection.leaving,
      kept: connection.kept,
      file: connection.file,
      again: connection.again,
      finished: connection.finished,
      leave: connection.leave,
      stay: connection.stay,
      leaveAnyway: connection.leaveAnyway,
      revisionOf: connection.revisionOf,
      forgetKept: connection.forgetKept,
      say: connection.say,
      sayMoved: connection.#sayings.sayMoved,
      waysBack: connection.#sayings.waysBack,
      follow: connection.#following.follow,
      takeBack: connection.takeBack,
      toReview: connection.toReview,
      answered: connection.answered,
      share: connection.share,
      decide: connection.decide,
      signOut: connection.signOut,
      workIn: connection.workIn,
      library: Library.forWorkspace(connection.library),
      prepare: connection.#files.prepare,
    }
  }
  readonly calls: Calls
  readonly wire: Wire
  readonly pages: PersonPages
  readonly session: Session
  readonly library: Library<E>
  readonly papers: Papers
  readonly people: Resource<People>
  readonly planAndUse: Resource<PlanAndUse>
  readonly connecting: Resource<Connecting>
  readonly places: Resource<readonly Place[]>
  readonly ownerless: Resource<readonly Ownerless[]>
  readonly sources: Shelf<SourceFile>
  readonly access: Shelf<Access>
  readonly approvals: Shelf<readonly ApprovalShown[]>
  readonly toApprove: Store<readonly ToApprove[]>
  readonly sayings: Store<readonly Saying[]>
  readonly leaving: Store<readonly Leaving[]>
  readonly kept: Store<ReadonlyMap<string, readonly Kept[]>>
  readonly say: (message: string) => void
  readonly #sayings: Sayings
  readonly #following: Following
  readonly #scope = new Scope()
  readonly #office: Office
  readonly #files: OpenFiles<E>
  readonly file: OpenFiles<E>['file']
  readonly arrive: OpenFiles<E>['arrive']
  readonly offered: OpenFiles<E>['offered']
  readonly again: OpenFiles<E>['again']
  readonly prepare: (kind: FileKind | E) => void
  readonly handOver: OpenFiles<E>['handOver']
  readonly finished: OpenFiles<E>['finished']
  readonly leave: OpenFiles<E>['leave']
  readonly stay: OpenFiles<E>['stay']
  readonly leaveAnyway: OpenFiles<E>['leaveAnyway']
  readonly revisionOf: OpenFiles<E>['revisionOf']
  readonly isUnsaved: OpenFiles<E>['isUnsaved']
  readonly forgetKept: OpenFiles<E>['forgetKept']
  readonly #life = new Lifetime()
  readonly #line: LibraryLine
  #whose: string | undefined
  #renewing: 'no' | 'now' | 'just' = 'no'
  #watching: Lifetime | undefined
  #going: (() => void) | undefined

  constructor(
    office: Office,
    door: Door,
    openersFor: (wire: Wire) => Openers<NoInfer<E>>,
    additional: readonly E[] = [],
  ) {
    this.#office = office
    this.calls = new Calls(door, this.#life, (why) => {
      this.#signedOut(why)
    })
    this.pages = new PersonPages(this.calls)
    this.wire = new Wire(door, this.calls, this.pages.ticket)

    const openers = openersFor(this.wire)
    this.session = new Session(this.pages, this.calls, {
      came: (me) => {
        this.#came(me)
      },
      isRenewing: () => this.#renewing === 'now',
      wants: () => fileOf(this.#office),
    })
    this.toApprove = this.#scope.store<readonly ToApprove[]>([])
    this.sayings = this.#scope.store<readonly Saying[]>([])
    this.#following = new Following(this.toApprove)
    const waysBack = this.#scope.store<WaysBack>(new Map())
    this.#sayings = new Sayings(this.sayings, waysBack, this.#life, async (of, what) => {
      try {
        await this.takeBack(of, what)
      } finally {
        await this.library.refresh()
      }
    })
    this.say = this.#sayings.say
    this.leaving = this.#scope.store<readonly Leaving[]>([])
    this.kept = this.#scope.store<ReadonlyMap<string, readonly Kept[]>>(new Map())
    this.library = new Library(this.wire, this.#scope, additional)
    this.papers = new Papers(this.wire, this.#scope)
    this.#line = new LibraryLine(door, this.pages.ticket, (workspaces) => {
      this.#freshen(workspaces)
    })
    this.people = this.#scope.resource(this.pages.people)
    this.planAndUse = this.#scope.resource(this.pages.planAndUse)
    this.connecting = this.#scope.resource(this.pages.connecting)
    this.places = this.#scope.resource(this.pages.places)
    this.ownerless = this.#scope.resource(this.pages.ownerless)
    this.sources = this.#scope.shelf(this.wire.source)
    this.access = this.#scope.shelf(this.pages.access)
    this.approvals = this.#scope.shelf<readonly ApprovalShown[]>((ids) =>
      Promise.all(ids.split(' ').map(this.pages.approval)),
    )

    this.#files = new OpenFiles(
      office,
      openers,
      this,
      {
        watching: () => this.#watching !== undefined,
        openedBy: (me) => {
          this.#whose ??= keyOf(me)
        },
      },
      additional,
    )
    this.file = this.#files.file
    this.arrive = this.#files.arrive
    this.offered = this.#files.offered
    this.again = this.#files.again
    this.prepare = this.#files.prepare
    this.handOver = this.#files.handOver
    this.finished = this.#files.finished
    this.leave = this.#files.leave
    this.stay = this.#files.stay
    this.leaveAnyway = this.#files.leaveAnyway
    this.revisionOf = this.#files.revisionOf
    this.isUnsaved = this.#files.isUnsaved
    this.forgetKept = this.#files.forgetKept
  }

  readonly follow = (outcomes: Outcome | readonly Outcome[], after: () => void, left?: () => void): void => {
    this.#following.follow(
      outcomes,
      () => {
        after()
      },
      left,
    )
  }
  readonly takeBack = async (of: readonly string[], what: string): Promise<TakenBack> => {
    const caller = Calls.callerOf(this.calls),
      done = await this.papers.undo(of)
    caller.check()
    if (done.review !== undefined) {
      this.toReview(done.review)
      return 'needs_review'
    }
    if (done.approval !== undefined) {
      try {
        const approved = await caller.wait(
          () =>
            new Promise<boolean>((go) => {
              this.follow(
                done,
                () => {
                  go(true)
                },
                () => {
                  go(false)
                },
              )
            }),
        )
        caller.check()
        if (!approved) return 'left'
      } catch (error) {
        if (error instanceof Failure && (error.reason === 'someone_else' || error.reason === 'closed')) return 'left'
        throw error
      }
    }
    this.say(`Took back: ${what}`)
    return 'done'
  }
  readonly toReview = (address: string): void => {
    this.#office.show(screenAt(address).screen)
    this.say('Others have changed some of it since. Decide what goes back')
  }
  readonly answered = (ids: string): void => {
    this.toApprove.put(this.toApprove.view().filter((asked) => asked.ids !== ids))
  }
  readonly share = async (id: string, change: InputOf<'share'>['change']): Promise<void> => {
    const reply = await this.calls.act('share', { id, change }),
      again = this.access.of(id).refresh
    this.follow(outcomeOf(reply.approvalUrl), () => {
      void again()
    })
    await again()
  }
  readonly decide = async (ids: readonly string[], yes: boolean): Promise<void> => {
    try {
      for (const id of ids) {
        const decisions = [{ item: id, choice: yes ? 'approve' : 'decline' }],
          { change } = await this.calls.act('decide', { id, decisions })
        if (yes && change !== undefined) this.#following.approved(id, change)
      }
    } finally {
      await Promise.all([this.library.refresh(), this.access.refresh(), this.approvals.refresh()])
    }
  }
  readonly signedInAgain = (): void => {
    void this.session.again()
  }

  readonly wake = (): void => {
    this.#going?.()
    this.#going = undefined
    if (this.#watching !== undefined) return
    const watching = new Lifetime()
    this.#watching = watching
    watching.every(everySoOften, () => {
      if (document.visibilityState === 'visible' && !this.#line.connected) this.#freshen([])
    })
    watching.every(lookAgainAfter, () => {
      if (document.visibilityState === 'visible') void this.session.look()
    })
    watching.every(whileAgentDecides, () => {
      if (document.visibilityState === 'visible') void this.papers.followAgent()
    })
    watching.listen<DocumentEventMap, 'visibilitychange'>(document, 'visibilitychange', () => {
      this.#watchLibrary()
    })
    watching.until(this.#line.rest)
    watching.listen<WindowEventMap, 'focus'>(window, 'focus', () => {
      if (this.#office.settings.signIn === undefined && this.session.view().state === 'out') this.signedInAgain()
      else {
        void this.session.look()
        if (!this.#line.connected) this.#freshen([])
      }
    })
    this.#files.guardWork()
    this.#watchLibrary()
    void this.session.who()
    this.#files.openAll()
  }
  readonly rest = (): void => {
    this.#going ??= this.#life.after(beforeGoing, () => {
      this.#going = undefined
      this.#watching?.close()
      this.#watching = undefined

      this.#files.rest()
    })
  }
  #watchLibrary(): void {
    if (document.visibilityState === 'hidden') this.#line.rest()
    else if (this.#watching !== undefined && this.session.me !== undefined) this.#line.watch()
  }
  #freshen(workspaces: readonly string[]): void {
    if (this.session.me === undefined) return
    this.library.changedIn(workspaces).catch((error: unknown) => {
      report(error, () => undefined)
    })
    for (const shelf of [this.access, this.approvals, this.papers.draft]) void shelf.refresh()
  }
  readonly workIn = async (place: string): Promise<void> => {
    await this.#files.finishAll()
    await this.session.workIn(place)
  }
  readonly signOut = async (): Promise<void> => {
    await this.#files.finishAll()
    await this.session.signOut()
    this.#startAfresh()
  }
  #came(me: Me): void {
    this.#renewing = 'no'
    if (this.#whose !== undefined && this.#whose !== keyOf(me)) this.#startAfresh()
    this.#whose = keyOf(me)

    this.#files.refresh()
    this.#files.openAll()
    this.#watchLibrary()
  }
  #startAfresh(): void {
    this.calls.forgetPerson()

    this.#files.clear()
    this.#scope.clear()
    this.#office.clear()
    this.#line.rest()
    this.#whose = undefined
  }
  #signedOut(why: string | undefined): void {
    if (this.#office.settings.signIn === undefined || this.#renewing === 'just' || why !== undefined) {
      this.#renewing = 'no'
      this.session.ended(why)
    } else this.renew()
  }
  readonly renew = (): void => {
    const { signIn } = this.#office.settings
    if (signIn === undefined || this.#renewing === 'now') return
    this.#renewing = 'now'
    signIn()
      .then((token) => {
        this.#renewing = 'just'
        this.#office.signIn(token)
      })
      .catch((error: unknown) => {
        report(error, () => {
          this.#renewing = 'no'
          this.session.ended()
        })
      })
  }
}
