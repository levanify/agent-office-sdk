import { isRefusal, refuse, type Refusal } from '@office/core'
import { accessChange } from '../store/access-change.ts'
import { grant } from '../store/grant.ts'
import { invite } from '../store/invite.ts'
import { member } from '../store/member.ts'
import { moveOut } from '../store/move-out.ts'
import { person } from '../store/person.ts'
import { session } from '../store/session.ts'
import { signingKey } from '../store/signing-key.ts'
import { team } from '../store/team.ts'
import { teamMember } from '../store/team-member.ts'
import { artifact } from '../store/artifact.ts'
import { workspace } from '../store/workspace.ts'
import { ending } from '../store/together/ending.ts'
import { stillStands } from './still-stands.ts'
import { approvalShown } from '../store/together/approval-shown.ts'
import { sharing } from '../store/together/sharing.ts'
import { DoorShut, freshId, freshKey, printOf, type Database, type Entered, type Transaction } from '../store/together/transaction.ts'
import { keyInCode } from './move-code.ts'
import { myFiles } from './location.ts'
import { needs, notThere, roleFrom } from './roles.ts'
import { freshPair, readPublicKey, type GivenKey } from './signing-key.ts'
import { untilGone } from './why-closed.ts'
import { addressesFor } from './who-sees-addresses.ts'
import { whyShut } from './why-shut.ts'

type Run<T> = (tx: Transaction, who: Entered) => Promise<T | Refusal>
class Undone extends Error { readonly refusal: Refusal; constructor(refusal: Refusal) { super(refusal.message); this.refusal = refusal } }
const onlyWeb = (who: Entered): Refusal | undefined => (who.kind === 'web' ? undefined : refuse('not_allowed', 'Only a person can do this, on our own page'))
const onlyAdministrator = (who: Entered): Refusal | undefined => onlyWeb(who) ?? (who.administrator ? undefined : refuse('not_allowed', 'Only an administrator can do this'))
const mostSigningKeys = 20, daysForOwners = 7

export class Settings {
  readonly #database: Database
  readonly #accessChanged: (organisation: string) => void
  constructor(database: Database, accessChanged: (organisation: string) => void) { this.#database = database; this.#accessChanged = accessChanged }

  #sees<T>(key: string, may: (who: Entered) => Refusal | undefined, run: Run<T>): Promise<T | Refusal> { return this.#run(key, may, run, () => undefined) }
  #as<T>(key: string, may: (who: Entered) => Refusal | undefined, run: Run<T>): Promise<T | Refusal> { return this.#run(key, may, run, this.#accessChanged) }
  async #run<T>(key: string, may: (who: Entered) => Refusal | undefined, run: Run<T>, after: (organisation: string) => void): Promise<T | Refusal> {
    try {
      const done = await this.#database.as(key, async (tx, who) => {
        const result = who.resource === '' ? may(who) ?? await run(tx, who) : refuse('not_allowed', 'This key was made for another address')
        if (isRefusal(result)) throw new Undone(result)
        return { result, organisation: who.organisation_id }
      })
      after(done.organisation)
      return done.result
    } catch (error) {
      if (error instanceof Undone) return error.refusal
      if (error instanceof DoorShut && error.reason === 'last_administrator') return refuse('invalid', 'This is the last administrator who can sign in here. Make somebody else one first')
      const shut = whyShut(error, new Date())
      if (shut !== undefined) return shut
      throw error
    }
  }
  me(key: string) { return this.#sees(key, () => undefined, async (tx, who) => {
    const move = await tx.one(moveOut.one, {}), [its, asked] = await Promise.all([who.person_id, move?.asked_by].map(async (id) => (id === undefined ? undefined : (await tx.all(person.some, { ids: [id] }))[0])))
    return { person: { id: who.person_id, name: who.person, email: its?.email ?? '', colour: who.colour }, organisation: { id: who.organisation_id, name: who.organisation }, administrator: who.administrator, generation: who.generation, myFiles: await myFiles(tx, who), administrators: (await tx.all(person.administrators, {})).map(({ name }) => name), planEndsAt: who.plan_ends_at, move: move === undefined ? undefined : { from: move.goes_from, by: asked?.name ?? 'An administrator' } }
  }) }
  deleteOrganisation(key: string, name: string, at: Date): Promise<{ readonly until: Date } | Refusal> {
    return this.#as(key, onlyAdministrator, async (tx, who) => {
      if (name.trim() !== who.organisation) return refuse('invalid', `To delete everything, type the name of the organisation as it is written here: ${who.organisation}`)
      await tx.tell(ending.askToDelete, { at })
      return { until: untilGone(at) }
    })
  }
  planAndUse(key: string) { return this.#sees(key, onlyAdministrator, async (tx) => await tx.one(ending.planAndUse, {}) ?? notThere()) }
  movesFrom(key: string): Promise<{ readonly from: Date | undefined } | Refusal> { return this.#sees(key, onlyAdministrator, async (tx) => ({ from: (await tx.one(moveOut.one, {}))?.goes_from })) }
  askToMove(key: string, code: string, at: Date): Promise<{ readonly from: Date } | Refusal> {
    return this.#as(key, onlyAdministrator, async (tx) => {
      const its = keyInCode(code)
      if (isRefusal(its)) return its
      if (await tx.one(moveOut.one, {}) !== undefined) return refuse('invalid', 'A move has been asked for already. Take that back first')
      const from = (await tx.one(artifact.anyRestricted, {}))?.any === true ? new Date(at.getTime() + daysForOwners * 86_400_000) : at
      await tx.tell(moveOut.ask, { code, from })
      return { from }
    })
  }
  cancelMove(key: string): Promise<true | Refusal> { return this.#as(key, onlyAdministrator, async (tx) => (await tx.tell(moveOut.cancel, {}) === 1 ? true : refuse('not_found', 'No move has been asked for'))) }
  addWorkspace(key: string, name: string, zone: string): Promise<{ readonly id: string } | Refusal> {
    return this.#as(key, onlyWeb, async (tx, who) => {
      if (name.trim() === '' || name.length > 100 || name.includes('/')) return refuse('invalid', 'A workspace name has 1 to 100 characters, and no slash')
      if (!Intl.supportedValuesOf('timeZone').includes(zone) && zone !== 'UTC') return refuse('invalid', 'This time zone is not known. It is like "Asia/Singapore"')
      const id = freshId('w')
      await tx.tell(workspace.add, { id, name, personal: false, zone })
      await tx.tell(grant.put, { id: freshId('g'), workspace: id, artifact: null, person: who.person_id, team: null, everyone: false, role: 4 })
      return { id }
    })
  }
  people(key: string) {
    return this.#sees(key, () => undefined, async (tx, who) => {
      const all = await tx.all(sharing.people, {}), withAddress = await addressesFor(tx, who.session_id) === 'shown'
      return all.map(({ email, ...its }) => ({ ...its, ...(withAddress ? { email } : {}) }))
    })
  }
  invites(key: string) { return this.#sees(key, onlyAdministrator, (tx) => tx.all(invite.all, {})) }
  invite(key: string, email: string, administrator: boolean): Promise<{ readonly id: string; readonly key: string } | Refusal> {
    return this.#as(key, onlyAdministrator, async (tx) => {
      const id = freshId('n'), fresh = freshKey('in')
      if (!/^[^\s@]+@[^\s@]+$/.test(email)) return refuse('invalid', 'This is not an email address')
      await tx.tell(invite.add, { id, print: printOf(fresh), email: email.toLowerCase(), administrator })
      return { id, key: fresh }
    })
  }
  withdrawInvite(key: string, id: string): Promise<true | Refusal> { return this.#as(key, onlyAdministrator, async (tx) => (await tx.tell(invite.remove, { id }) === 1 ? true : refuse('not_found', 'This invitation was used or withdrawn already'))) }
  setAdministrator(key: string, person: string, on: boolean): Promise<true | Refusal> {
    return this.#as(key, onlyAdministrator, async (tx) => {
      return await tx.tell(member.setAdministrator, { person, on }) === 1 ? true : refuse('not_found', 'This person is not a member')
    })
  }
  removePerson(key: string, person: string): Promise<true | Refusal> {
    return this.#as(key, onlyAdministrator, async (tx) => {
      if (await tx.tell(member.leave, { person }) !== 1) return refuse('not_found', 'This person is not a member')
      await tx.tell(session.endAll, { person })
      await tx.tell(teamMember.removeFromAll, { person })
      await tx.tell(grant.removeFrom, { person })
      await tx.tell(accessChange.add, { id: freshId('k'), about: person, approval: null, what: JSON.stringify({ kind: 'left' }) })
      return true
    })
  }
  letBack(key: string, person: string): Promise<true | Refusal> {
    return this.#as(key, onlyAdministrator, async (tx) => {
      if (await tx.tell(member.comeBack, { person }) !== 1) return refuse('not_found', 'Nobody with this ID has been removed')
      await tx.tell(accessChange.add, { id: freshId('k'), about: person, approval: null, what: JSON.stringify({ kind: 'joined' }) })
      return true
    })
  }
  signingKeys(key: string) { return this.#sees(key, onlyAdministrator, (tx) => tx.all(signingKey.live, {})) }
  addSigningKey(key: string, name: string, given: GivenKey | undefined): Promise<{ readonly id: string; readonly algorithm: string; readonly organisation: string; readonly secret?: string } | Refusal> {
    return this.#as(key, onlyAdministrator, async (tx, who) => {
      const pair = given === undefined ? freshPair() : undefined, open = pair?.open ?? readPublicKey(given ?? ''), id = freshId('y')
      if (isRefusal(open)) return open
      if (name.trim() === '' || name.length > 100) return refuse('invalid', 'Give the key a name of 1 to 100 characters, such as the application that signs with it')
      if ((await tx.all(signingKey.live, {})).length >= mostSigningKeys) return refuse('invalid', `There are ${mostSigningKeys} signing keys already. End one first`)
      await tx.tell(signingKey.add, { id, name: name.trim(), algorithm: open.algorithm, publicKey: open.text })
      await tx.tell(accessChange.add, { id: freshId('k'), about: id, approval: null, what: JSON.stringify({ kind: 'signing key added', name: name.trim() }) })
      return { id, algorithm: open.algorithm, organisation: who.organisation_id, ...(pair === undefined ? {} : { secret: pair.secret }) }
    })
  }
  endSigningKey(key: string, id: string): Promise<true | Refusal> {
    return this.#as(key, onlyAdministrator, async (tx) => {
      if (await tx.tell(signingKey.end, { id }) !== 1) return refuse('not_found', 'This signing key has ended already')
      await tx.tell(session.endSigned, { key: id })
      await tx.tell(accessChange.add, { id: freshId('k'), about: id, approval: null, what: JSON.stringify({ kind: 'signing key ended' }) })
      return true
    })
  }
  approval(key: string, id: string) { return this.#sees(key, onlyWeb, async (tx) => { const its = await tx.one(approvalShown.one, { id }); return its !== undefined && await stillStands(tx, its.rests) ? its : notThere() }) }
  access(key: string, id: string) {
    return this.#sees(key, () => undefined, async (tx, who) => {
      const file = id.startsWith('a_') ? await tx.one(artifact.one, { id }) : undefined, space = await tx.one(workspace.one, { id: file?.workspace_id ?? id }), no = needs(roleFrom(file === undefined ? space?.role : file.role), 'editor')
      if (no !== undefined) return no
      const names = new Map([...await tx.all(sharing.people, {}), ...await tx.all(team.all, {})].map((x) => [x.id, x])), about = [{ id, from: undefined }, ...(file === undefined || file.restricted ? [] : [{ id: file.workspace_id, from: space === undefined || space.role === null ? 'its workspace' : space.name }])]
      const withAddress = await addressesFor(tx, who.session_id) === 'shown'
      const found = await Promise.all(about.map(async ({ id: on, from }) => (await tx.all(grant.on, { about: on })).map((g) => {
        const whose = g.person_id ?? g.team_id ?? 'everyone', its = names.get(whose)
        return { id: whose, name: its?.name ?? 'Everyone in the organisation', kind: g.person_id !== null ? 'person' : g.team_id !== null ? 'team' : 'everyone', role: roleFrom(g.role) ?? 'viewer', ...(withAddress && its !== undefined && 'email' in its ? { email: its.email } : {}), ...(from === undefined ? {} : { from }) }
      })))
      return { restricted: file?.restricted === true, people: found.flat() }
    })
  }
  ownerless(key: string) { return this.#sees(key, onlyAdministrator, (tx) => tx.all(grant.ownerless, {})) }
  giveOwner(key: string, id: string, person: string): Promise<true | Refusal> {
    return this.#as(key, onlyAdministrator, async (tx) => {
      if (!(await tx.all(grant.ownerless, {})).some((a) => a.id === id)) return refuse('not_allowed', 'This file has an owner. Ask them to share it')
      if (!(await tx.all(member.active, {})).some((m) => m.person_id === person)) return refuse('not_found', 'This person is not a member')
      await tx.tell(grant.put, { id: freshId('g'), workspace: null, artifact: id, person, team: null, everyone: false, role: 4 })
      await tx.tell(accessChange.add, { id: freshId('k'), about: id, approval: null, what: JSON.stringify({ kind: 'give', to: person, role: 'owner' }) })
      return true
    })
  }
  teams(key: string) { return this.#sees(key, () => undefined, async (tx) => ({ teams: await tx.all(team.all, {}), members: await tx.all(teamMember.all, {}) })) }
  addTeam(key: string, name: string): Promise<{ readonly id: string } | Refusal> { return this.#as(key, onlyAdministrator, async (tx) => { const id = freshId('t'); if (name.trim() === '') return refuse('invalid', 'A team needs a name'); await tx.tell(team.add, { id, name }); return { id } }) }
  putInTeam(key: string, teamId: string, person: string, on: boolean): Promise<true | Refusal> {
    return this.#as(key, onlyAdministrator, async (tx) => {
      if (!(await tx.all(team.all, {})).some((t) => t.id === teamId) || !(await tx.all(member.active, {})).some((m) => m.person_id === person)) return refuse('not_found', 'This team or person is not here')
      await tx.tell(on ? teamMember.add : teamMember.remove, { team: teamId, person })
      await tx.tell(accessChange.add, { id: freshId('k'), about: teamId, approval: null, what: JSON.stringify({ kind: on ? 'joined' : 'left', person }) })
      return true
    })
  }
  sessions(key: string) { return this.#sees(key, () => undefined, (tx) => tx.all(session.mine, {})) }
  signOut(key: string): Promise<true | Refusal> { return this.#as<true>(key, () => undefined, async (tx, who) => { await tx.tell(session.end, { id: who.session_id }); return true }) }
  endSession(key: string, id: string): Promise<true | Refusal> { return this.#as(key, onlyWeb, async (tx) => (await tx.tell(session.end, { id }) === 1 ? true : refuse('not_found', 'This session has ended already'))) }
}
