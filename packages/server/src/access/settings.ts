import { isRefusal, refuse, type Refusal } from '@office/core'
import { accessChange } from '../store/access-change.ts'
import { grant } from '../store/grant.ts'
import { moveOut } from '../store/move-out.ts'
import { person } from '../store/person.ts'
import { artifact } from '../store/artifact.ts'
import { workspace } from '../store/workspace.ts'
import { ending } from '../store/together/ending.ts'
import { stillStands } from './still-stands.ts'
import { approvalShown } from '../store/together/approval-shown.ts'
import { sharing } from '../store/together/sharing.ts'
import { DoorShut, freshId, type Database, type Entered, type Transaction } from '../store/together/transaction.ts'
import { keyInCode } from './move-code.ts'
import { myFiles } from './location.ts'
import { needs, notThere, roleFrom } from './roles.ts'
import { isAlone, memberIn, principalIn } from './places.ts'
import type { Crowd } from './crowd.ts'
import type { Visitors } from './visitors.ts'
import { untilGone, whyClosed } from './why-closed.ts'
import { unlessShut, whyShut } from './why-shut.ts'

type Run<T> = (tx: Transaction, who: Entered) => Promise<T | Refusal>
class Undone extends Error {
  readonly refusal: Refusal
  constructor(refusal: Refusal) {
    super(refusal.message)
    this.refusal = refusal
  }
}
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

  #sees<T>(key: string, may: (who: Entered) => Refusal | undefined, run: Run<T>): Promise<T | Refusal> {
    return this.#run(key, may, run, () => undefined)
  }
  #as<T>(key: string, may: (who: Entered) => Refusal | undefined, run: Run<T>): Promise<T | Refusal> {
    return this.#run(key, may, run, this.#accessChanged)
  }
  async #run<T>(
    key: string,
    may: (who: Entered) => Refusal | undefined,
    run: Run<T>,
    after: (organisation: string) => void,
  ): Promise<T | Refusal> {
    try {
      const done = await this.#database.as(key, async (tx, who) => {
        const result = may(who) ?? (await run(tx, who))
        if (isRefusal(result)) throw new Undone(result)
        return { result, organisation: who.organisation_id }
      })
      after(done.organisation)
      return done.result
    } catch (error) {
      if (error instanceof Undone) return error.refusal
      const shut = whyShut(error, new Date())
      if (shut !== undefined) return shut
      throw error
    }
  }
  me(key: string) {
    return this.#sees(
      key,
      () => undefined,
      async (tx, who) => {
        const move = await tx.one(moveOut.one, {}),
          [asked] = move === undefined ? [] : await tx.all(person.some, { ids: [move.asked_by] })
        return {
          person: { id: who.person_id, name: who.person, colour: who.colour },
          organisation: { id: who.organisation_id, name: who.organisation },
          session: who.session_id,
          administrator: who.administrator,
          mayBeShared: who.kind === 'web' && !isAlone(who.organisation_id),
          generation: who.generation,
          myFiles: await myFiles(tx, who),
          administrators: (await tx.all(person.administrators, {})).map(({ name }) => name),
          planEndsAt: who.plan_ends_at,
          move: move === undefined ? undefined : { from: move.goes_from, by: asked?.name ?? 'An administrator' },
        }
      },
    )
  }
  deleteOrganisation(key: string, name: string, at: Date): Promise<{ readonly until: Date } | Refusal> {
    return this.#as(key, onlyAdministrator, async (tx, who) => {
      if (name.trim() !== who.organisation)
        return refuse(
          'invalid',
          `To delete everything, type the name of the organisation as it is written here: ${who.organisation}`,
        )
      await tx.tell(ending.askToDelete, { at })
      return { until: untilGone(at) }
    })
  }
  planAndUse(key: string) {
    return this.#sees(key, onlyAdministrator, async (tx) => (await tx.one(ending.planAndUse, {})) ?? notThere())
  }
  movesFrom(key: string): Promise<{ readonly from: Date | undefined } | Refusal> {
    return this.#sees(key, onlyAdministrator, async (tx) => ({ from: (await tx.one(moveOut.one, {}))?.goes_from }))
  }
  askToMove(key: string, code: string, at: Date): Promise<{ readonly from: Date } | Refusal> {
    return this.#as(key, onlyAdministrator, async (tx) => {
      const its = keyInCode(code)
      if (isRefusal(its)) return its
      if ((await tx.one(moveOut.one, {})) !== undefined)
        return refuse('invalid', 'A move has been asked for already. Take that back first')
      const from =
        (await tx.one(artifact.anyRestricted, {}))?.any === true
          ? new Date(at.getTime() + daysForOwners * 86_400_000)
          : at
      await tx.tell(moveOut.ask, { code, from })
      return { from }
    })
  }
  cancelMove(key: string): Promise<true | Refusal> {
    return this.#as(key, onlyAdministrator, async (tx) =>
      (await tx.tell(moveOut.cancel, {})) === 1 ? true : refuse('not_found', 'No move has been asked for'),
    )
  }
  addWorkspace(key: string, name: string, zone: string): Promise<{ readonly id: string } | Refusal> {
    return this.#as(key, onlyWeb, async (tx, who) => {
      if (name.trim() === '' || name.length > 100 || name.includes('/'))
        return refuse('invalid', 'A workspace name has 1 to 100 characters, and no slash')
      if (!Intl.supportedValuesOf('timeZone').includes(zone) && zone !== 'UTC')
        return refuse('invalid', 'This time zone is not known. It is like "Asia/Singapore"')
      const id = freshId('w')
      await tx.tell(workspace.add, { id, name, personal: false, zone })
      await tx.tell(grant.forMaker, { id: freshId('g'), workspace: id, principal: who.own })
      return { id }
    })
  }
  people(key: string) {
    return unlessShut(async () => {
      const { organisation } = await this.#visitors.of(key)
      await this.#crowd.know(organisation.id, true)
      return this.#sees(
        key,
        () => undefined,
        async (tx) =>
          (await tx.all(sharing.people, {})).map((one) => ({ ...one, principal: memberIn(organisation.id, one.id) })),
      )
    })
  }
  approval(key: string, id: string) {
    return this.#sees(key, onlyWeb, async (tx) => {
      const its = await tx.one(approvalShown.one, { id })
      return its !== undefined && (await stillStands(tx, its.rests)) ? its : notThere()
    })
  }
  access(key: string, id: string) {
    return this.#sees(
      key,
      () => undefined,
      async (tx) => {
        const file = id.startsWith('a_') ? await tx.one(artifact.one, { id }) : undefined,
          space = await tx.one(workspace.one, { id: file?.workspace_id ?? id }),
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
        const found = await Promise.all(
          about.map(async ({ on, from }) =>
            (await tx.all(grant.on, { about: on })).map(({ principal, kind, name, role }) => ({
              id: principal,
              name,
              kind,
              role: roleFrom(role) ?? 'viewer',
              ...(from === undefined ? {} : { from }),
            })),
          ),
        )
        return { restricted: file?.restricted === true, people: found.flat() }
      },
    )
  }
  shared(key: string, id: string) {
    return this.#sees(
      key,
      () => undefined,
      async (tx, who) => {
        const file = id.startsWith('a_') ? await tx.one(artifact.one, { id }) : undefined,
          space = file === undefined ? await tx.one(workspace.one, { id }) : undefined,
          role = roleFrom(file?.role ?? space?.role),
          name = file?.title ?? space?.name
        if (role === undefined || name === undefined || space?.mine === true) return notThere()
        if (isAlone(who.organisation_id))
          return refuse(
            'invalid',
            'This belongs to you alone, so it cannot be shared. Make it in an organisation to work on it with others',
          )
        const shares = (await tx.all(grant.on, { about: id })).flatMap(({ principal: id, role: rank }) => {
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
          showsOthers: (await tx.one(sharing.showsOthers, { about: id }))?.shows === true,
        }
      },
    )
  }
  ownerless(key: string) {
    return this.#sees(key, onlyAdministrator, (tx) => tx.all(grant.ownerless, {}))
  }
  async giveOwner(key: string, id: string, whom: string): Promise<true | Refusal> {
    return unlessShut(async () => {
      const {
          organisation: { id: organisation },
          own,
          person: me,
        } = await this.#visitors.of(key),
        principal = whom === me.id ? own : memberIn(organisation, whom),
        met = principal === own ? true : await this.#crowd.meet(organisation, principal)
      return isRefusal(met)
        ? met
        : this.#as(key, onlyAdministrator, async (tx) => {
            if (!(await tx.all(grant.ownerless, {})).some((a) => a.id === id))
              return refuse('not_allowed', 'This file has an owner. Ask them to share it')
            await tx.tell(grant.put, { id: freshId('g'), workspace: null, artifact: id, principal, role: 4 })
            await tx.tell(accessChange.add, {
              id: freshId('k'),
              about: id,
              approval: null,
              what: JSON.stringify({ kind: 'give', to: principal, role: 'owner' }),
            })
            return true as const
          })
    })
  }
  closed(
    key: string,
  ): Promise<{ readonly name: string; readonly says: string; readonly mayBringBack: boolean } | Refusal> {
    return unlessShut(async () => {
      const { organisation, administrator, belongs } = await this.#visitors.of(key),
        its = !belongs
          ? undefined
          : await this.#database.atTheDoor((tx) => tx.one(ending.closed, { organisation: organisation.id }))
      if (its === undefined) return refuse('not_found', 'This organisation is open')
      const { name, closed_for: why, closed_at: at, closed_by: by } = its
      return { name, says: whyClosed({ name, why, at, by }), mayBringBack: administrator && why === 'asked' }
    })
  }
  bringBack(key: string, at: Date): Promise<true | Refusal> {
    return unlessShut(async () => {
      const {
          organisation: { id: organisation },
          administrator,
          kind,
        } = await this.#visitors.of(key),
        no = refuse('not_allowed', 'This organisation cannot be brought back by you, or not any more')
      if (!administrator || kind !== 'web') return no
      try {
        await this.#database.atTheDoor((tx) => tx.tell(ending.bringBack, { organisation, at }))
      } catch (error) {
        if (error instanceof DoorShut && error.reason === 'not_found') return no
        throw error
      }
      this.#accessChanged(organisation)
      return true as const
    })
  }
}
