import { DateTime, Effect, Schema } from 'effect'
import type { DatabaseTrouble } from '../store/db/trouble.ts'
import { isRefusal, refuse, type Refusal } from '@office/core'
import { accessChange } from '../store/access-change.ts'
import { grant } from '../store/grant.ts'
import { moveOut } from '../store/move-out.ts'
import { person } from '../store/person.ts'
import { artifact } from '../store/artifact.ts'
import { workspace } from '../store/workspace.ts'
import { ending } from '../store/together/ending.ts'
import { mayUseChangeId, sent, usedForSomethingElse } from '../store/sent.ts'
import { stillStands } from './still-stands.ts'
import { approvalShown } from '../store/together/approval-shown.ts'
import { sharing } from '../store/together/sharing.ts'
import {
  freshId,
  isClash,
  printOfContent,
  type Database,
  type Entered,
  type Transaction,
} from '../store/together/transaction.ts'
import { keyInCode } from './move-code.ts'
import { myFiles } from './location.ts'
import { needs, notThere, roleFrom } from './roles.ts'
import { isAlone, memberIn, principalIn } from './places.ts'
import type { Crowd } from './crowd.ts'
import { surely, type Visitors } from './visitors.ts'
import { untilGone, whyClosed } from './why-closed.ts'
import { unlessShut } from './why-shut.ts'

type Run<T> = (tx: Transaction, who: Entered) => Effect.Effect<T | Refusal, DatabaseTrouble>
class Undone extends Schema.TaggedError<Undone, { readonly brand: unique symbol }>()('Undone', {
  refusal: Schema.declare((its): its is Refusal => isRefusal(its)),
}) {}
const onlyWeb = (who: Entered): Refusal | undefined =>
  who.kind === 'web' ? undefined : refuse('not_allowed', 'Only a person can do this, on our own page')
const onlyAdministrator = (who: Entered): Refusal | undefined =>
  onlyWeb(who) ?? (who.administrator ? undefined : refuse('not_allowed', 'Only an administrator can do this'))
const daysForOwners = 7

export class Settings {
  readonly #database: Database
  readonly #visitors: Visitors
  readonly #crowd: Crowd
  readonly #accessChanged: (organisation: string) => void
  constructor({
    database,
    visitors,
    crowd,
    accessChanged,
  }: {
    readonly database: Database
    readonly visitors: Visitors
    readonly crowd: Crowd
    readonly accessChanged: (organisation: string) => void
  }) {
    this.#database = database
    this.#visitors = visitors
    this.#crowd = crowd
    this.#accessChanged = accessChanged
  }

  #sees<T>(
    key: string,
    may: (who: Entered) => Refusal | undefined,
    run: Run<T>,
  ): Effect.Effect<T | Refusal, DatabaseTrouble> {
    return this.#run(key, may, run, () => undefined)
  }
  #as<T>(
    key: string,
    may: (who: Entered) => Refusal | undefined,
    run: Run<T>,
  ): Effect.Effect<T | Refusal, DatabaseTrouble> {
    return this.#run(key, may, run, this.#accessChanged)
  }
  #run<T>(
    key: string,
    may: (who: Entered) => Refusal | undefined,
    run: Run<T>,
    after: (organisation: string) => void,
  ): Effect.Effect<T | Refusal, DatabaseTrouble> {
    return Effect.gen({ self: this }, function* () {
      const done = yield* this.#database.as(key, (tx, who) =>
        Effect.gen(function* () {
          const result = may(who) ?? (yield* run(tx, who))
          if (isRefusal(result)) return yield* new Undone({ refusal: result })
          return { result, organisation: who.organisation_id }
        }),
      )
      after(done.organisation)
      return done.result
    }).pipe(
      Effect.catchTag('Undone', ({ refusal }) => Effect.succeed(refusal)),
      (work) => unlessShut(() => work),
    )
  }
  me(key: string) {
    return this.#sees(
      key,
      () => undefined,
      (tx, who) =>
        Effect.gen(function* () {
          const move = yield* tx.one(moveOut.one, {}),
            [asked] = move === undefined ? [] : yield* tx.all(person.some, { ids: [move.asked_by] })
          return {
            person: { id: who.person_id, name: who.person, colour: who.colour },
            organisation: { id: who.organisation_id, name: who.organisation },
            session: who.session_id,
            administrator: who.administrator,
            mayBeShared: who.kind === 'web' && !isAlone(who.organisation_id),
            generation: who.generation,
            myFiles: yield* myFiles(tx, who),
            administrators: (yield* tx.all(person.administrators, {})).map(({ name }) => name),
            planEndsAt: who.plan_ends_at,
            move: move === undefined ? undefined : { from: move.goes_from, by: asked?.name ?? 'An administrator' },
          }
        }),
    )
  }
  deleteOrganisation(
    key: string,
    name: string,
    at: Date,
  ): Effect.Effect<{ readonly until: Date } | Refusal, DatabaseTrouble> {
    return this.#as(key, onlyAdministrator, (tx, who) =>
      Effect.gen(function* () {
        if (name.trim() !== who.organisation)
          return refuse(
            'invalid',
            `To delete everything, type the name of the organisation as it is written here: ${who.organisation}`,
          )
        yield* tx.tell(ending.askToDelete, { at })
        return { until: untilGone(at) }
      }),
    )
  }
  planAndUse(key: string) {
    return this.#sees(key, onlyAdministrator, (tx) =>
      Effect.gen(function* () {
        return (yield* tx.one(ending.planAndUse, {})) ?? notThere()
      }),
    )
  }
  movesFrom(key: string): Effect.Effect<{ readonly from: Date | undefined } | Refusal, DatabaseTrouble> {
    return this.#sees(key, onlyAdministrator, (tx) =>
      Effect.gen(function* () {
        return { from: (yield* tx.one(moveOut.one, {}))?.goes_from }
      }),
    )
  }
  askToMove(key: string, code: string, at: Date): Effect.Effect<{ readonly from: Date } | Refusal, DatabaseTrouble> {
    return this.#as(key, onlyAdministrator, (tx) =>
      Effect.gen(function* () {
        const its = keyInCode(code)
        if (isRefusal(its)) return its
        if ((yield* tx.one(moveOut.one, {})) !== undefined)
          return refuse('invalid', 'A move has been asked for already. Take that back first')
        const from =
          (yield* tx.one(artifact.anyRestricted, {}))?.any === true
            ? DateTime.toDateUtc(DateTime.add(DateTime.fromDateUnsafe(at), { days: daysForOwners }))
            : at
        yield* tx.tell(moveOut.ask, { code, from })
        return { from }
      }),
    )
  }
  cancelMove(key: string): Effect.Effect<true | Refusal, DatabaseTrouble> {
    return this.#as(key, onlyAdministrator, (tx) =>
      Effect.gen(function* () {
        return (yield* tx.tell(moveOut.cancel, {})) === 1 ? true : refuse('not_found', 'No move has been asked for')
      }),
    )
  }
  addWorkspace(
    key: string,
    name: string,
    zone: string,
    changeId?: string,
  ): Effect.Effect<{ readonly id: string } | Refusal, DatabaseTrouble> {
    return this.#as(key, onlyWeb, (tx, who) =>
      Effect.gen(function* () {
        if (name.trim() === '' || name.length > 100 || name.includes('/'))
          return refuse('invalid', 'A workspace name has 1 to 100 characters, and no slash')
        if (!Intl.supportedValuesOf('timeZone').includes(zone) && zone !== 'UTC')
          return refuse('invalid', 'This time zone is not known. It is like "Asia/Singapore"')
        const { app, generation } = who,
          print = printOfContent({ name: 'addWorkspace', wish: { name, zone } })
        if (changeId !== undefined) {
          const no = mayUseChangeId(changeId, generation)
          if (no !== undefined) return no
          const before = yield* tx.one(sent.one, { app, changeId })
          if (before !== undefined)
            return before.print === print && before.did.workspace !== undefined
              ? { id: before.did.workspace }
              : usedForSomethingElse()
        }
        const id = freshId('w')
        if (changeId !== undefined)
          yield* tx.tell(sent.add, { app, changeId, request: null, print, did: JSON.stringify({ workspace: id }) })
        yield* tx.tell(workspace.add, { id, name, personal: false, zone })
        yield* tx.tell(grant.forMaker, { id: freshId('g'), workspace: id, principal: who.own })
        return { id }
      }),
    ).pipe(
      Effect.catchIf(isClash, () =>
        Effect.succeed(refuse('again', 'The same is being done right now. Send it again, with the same changeId')),
      ),
    )
  }
  people(key: string) {
    return unlessShut(() =>
      Effect.gen({ self: this }, function* () {
        const { organisation } = yield* this.#visitors.of(key)
        yield* this.#crowd.know(organisation.id, true)
        return yield* this.#sees(
          key,
          () => undefined,
          (tx) =>
            Effect.gen(function* () {
              return (yield* tx.all(sharing.people, {})).map((one) => ({
                ...one,
                principal: memberIn(organisation.id, one.id),
              }))
            }),
        )
      }),
    )
  }
  approval(key: string, id: string) {
    return this.#sees(key, onlyWeb, (tx) =>
      Effect.gen(function* () {
        const its = yield* tx.one(approvalShown.one, { id })
        return its !== undefined && (yield* stillStands(tx, its.rests)) ? its : notThere()
      }),
    )
  }
  access(key: string, id: string) {
    return this.#sees(
      key,
      () => undefined,
      (tx) =>
        Effect.gen(function* () {
          const file = id.startsWith('a_') ? yield* tx.one(artifact.one, { id }) : undefined,
            space = yield* tx.one(workspace.one, { id: file?.workspace_id ?? id }),
            no = needs(roleFrom(file === undefined ? space?.role : file.role), 'editor')
          if (no !== undefined) return no
          const about = [
            { on: id, from: undefined },
            ...(file === undefined || file.restricted
              ? []
              : [
                  {
                    on: file.workspace_id,
                    from: space === undefined || space.role === null ? 'its workspace' : space.name,
                  },
                ]),
          ]
          const found = yield* Effect.all(
            about.map(({ on, from }) =>
              Effect.gen(function* () {
                return (yield* tx.all(grant.on, { about: on })).map(({ principal, kind, name, role }) => ({
                  id: principal,
                  name,
                  kind,
                  role: roleFrom(role) ?? 'viewer',
                  ...(from === undefined ? {} : { from }),
                }))
              }),
            ),
            { concurrency: 'unbounded' },
          )
          return { restricted: file?.restricted === true, people: found.flat() }
        }),
    )
  }
  shared(key: string, id: string) {
    return this.#sees(
      key,
      () => undefined,
      (tx, who) =>
        Effect.gen(function* () {
          const file = id.startsWith('a_') ? yield* tx.one(artifact.one, { id }) : undefined,
            space = file === undefined ? yield* tx.one(workspace.one, { id }) : undefined,
            role = roleFrom(file?.role ?? space?.role),
            name = file?.title ?? space?.name
          if (role === undefined || name === undefined || space?.mine === true) return notThere()
          if (isAlone(who.organisation_id))
            return refuse(
              'invalid',
              'This belongs to you alone, so it cannot be shared. Make it in an organisation to work on it with others',
            )
          const shares = (yield* tx.all(grant.on, { about: id })).flatMap(({ principal: id, role: rank }) => {
            const has = roleFrom(rank),
              principal = principalIn(id)
            return has === undefined || principal === undefined ? [] : [{ principal, role: has }]
          })
          return {
            name,
            role,
            shares,
            organisation: who.organisation_id,
            generation: who.generation,
            showsOthers: (yield* tx.one(sharing.showsOthers, { about: id }))?.shows === true,
          }
        }),
    )
  }
  ownerless(key: string) {
    return this.#sees(key, onlyAdministrator, (tx) => tx.all(grant.ownerless, {}))
  }
  giveOwner(key: string, id: string, whom: string): Effect.Effect<true | Refusal, DatabaseTrouble> {
    return Effect.gen({ self: this }, function* () {
      return yield* unlessShut(() =>
        Effect.gen({ self: this }, function* () {
          const {
              organisation: { id: organisation },
              own,
              person: me,
            } = yield* this.#visitors.of(key),
            principal = whom === me.id ? own : memberIn(organisation, whom),
            met = principal === own ? true : yield* surely(this.#crowd.meet(organisation, principal))
          return isRefusal(met)
            ? met
            : yield* this.#as(key, onlyAdministrator, (tx) =>
                Effect.gen(function* () {
                  if (!(yield* tx.all(grant.ownerless, {})).some((a) => a.id === id))
                    return refuse('not_allowed', 'This file has an owner. Ask them to share it')
                  yield* tx.tell(grant.put, { id: freshId('g'), workspace: null, artifact: id, principal, role: 4 })
                  yield* tx.tell(accessChange.add, {
                    id: freshId('k'),
                    about: id,
                    approval: null,
                    what: JSON.stringify({ kind: 'give', to: principal, role: 'owner' }),
                  })
                  return true as const
                }),
              )
        }),
      )
    })
  }
  closed(
    key: string,
  ): Effect.Effect<
    { readonly name: string; readonly says: string; readonly mayBringBack: boolean } | Refusal,
    DatabaseTrouble
  > {
    return unlessShut(() =>
      Effect.gen({ self: this }, function* () {
        const { organisation, administrator, belongs } = yield* this.#visitors.of(key),
          its = !belongs
            ? undefined
            : yield* this.#database.atTheDoor((tx) => tx.one(ending.closed, { organisation: organisation.id }))
        if (its === undefined) return refuse('not_found', 'This organisation is open')
        const { name, closed_for: why, closed_at: at, closed_by: by } = its
        return { name, says: whyClosed({ name, why, at, by }), mayBringBack: administrator && why === 'asked' }
      }),
    )
  }
  bringBack(key: string, at: Date): Effect.Effect<true | Refusal, DatabaseTrouble> {
    return unlessShut(() =>
      Effect.gen({ self: this }, function* () {
        const {
            organisation: { id: organisation },
            administrator,
            kind,
          } = yield* this.#visitors.of(key),
          no = refuse('not_allowed', 'This organisation cannot be brought back by you, or not any more')
        if (!administrator || kind !== 'web') return no
        const isBack = yield* this.#database
          .atTheDoor((tx) => tx.tell(ending.bringBack, { organisation, at }))
          .pipe(
            Effect.as(true),
            Effect.catchTag('DoorShut', (shut) =>
              shut.reason === 'not_found' ? Effect.succeed(false) : Effect.fail(shut),
            ),
          )
        if (!isBack) return no
        this.#accessChanged(organisation)
        return true as const
      }),
    )
  }
}
