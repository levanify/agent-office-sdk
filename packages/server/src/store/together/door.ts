import { z } from 'zod'
import { defineTogether, given, sql } from '../db/table.ts'

const key = z.object({ key: z.string() })
const tokens = z.object({ key: z.string(), refresh: z.string(), key_ends_at: z.date() }).readonly()
export type Tokens = z.infer<typeof tokens>
export const Arrived = z.object({ person: z.string(), email: z.string(), organisation: z.string().nullable(), app: z.string(), app_name: z.string(), kind: z.string(), only_reads: z.boolean(), print: z.string() }).readonly()
export type Arrived = z.infer<typeof Arrived>
export const door = defineTogether([], {
  passwordOf: { gives: z.object({ subject: z.string(), salt: z.string(), hash: z.string() }), run: sql`select subject, salt, hash from door.password_of(${given('email')})` },
  arrive: { gives: key, run: sql`select door.arrive(${given('issuer')}, ${given('subject')}, ${given('email')}, ${given('checked')}, ${given('name')}, ${given('app')}, ${given('appName')}) as key` },
  organisations: { gives: z.object({ id: z.string(), name: z.string() }), run: sql`select id, name from door.organisations_of(${given('arrival')})` },
  choose: { run: sql`select door.choose(${given('arrival')}, ${given('organisation')})` },
  arrived: { gives: Arrived, run: sql`select * from door.arrived(${given('arrival')})` },
  start: { gives: z.object({ key: z.string(), ends_at: z.date() }), run: sql`select key, ends_at from door.start(${given('arrival')}, ${given('confirmed')})` },
  askFor: { gives: key, run: sql`select door.ask_for(${given('web')}, ${given('app')}, ${given('appName')}, ${given('kind')}, ${given('onlyReads')}, ${given('resource')}, ${given('days')}) as key` },
  foundOrganisation: { gives: z.object({ id: z.string() }), run: sql`select door.found_organisation(${given('arrival')}, ${given('name')}) as id` },
  invitation: { gives: z.object({ organisation: z.string(), email: z.string() }), run: sql`select organisation, email from door.invitation(${given('invite')})` },
  acceptInvite: { gives: z.object({ id: z.string() }), run: sql`select door.accept_invite(${given('arrival')}, ${given('invite')}) as id` },
  setPassword: { run: sql`select door.set_password(${given('key')}, ${given('email')}, ${given('subject')}, ${given('salt')}, ${given('hash')})` },
  firstForAWhile: { gives: z.object({ first: z.boolean() }), run: sql`select door.first_for_a_while(${given('print')}, ${given('seconds')}) as first` },
  hasAccount: { gives: z.object({ known: z.boolean() }), run: sql`select door.has_account(${given('email')}) as known` },
  signUp: { run: sql`select door.sign_up(${given('email')}, ${given('subject')}, ${given('salt')}, ${given('hash')})` },
  firstKey: { gives: z.object({ key: z.string().nullable() }), run: sql`select door.first_key() as key` },
  registerClient: { gives: z.object({ id: z.string() }), run: sql`select door.register_client(${given('name')}, ${given('redirects')}) as id` },
  client: { gives: z.object({ name: z.string(), redirects: z.array(z.string()) }), run: sql`select name, redirects from door.client_of(${given('id')})` },
  knowClient: { run: sql`select door.know_client(${given('address')}, ${given('name')}, ${given('redirects')})` },
  makeCode: { gives: key, run: sql`select door.make_code(${given('arrival')}, ${given('confirmed')}, ${given('client')}, ${given('redirect')}, ${given('challenge')}) as key` },
  useCode: { gives: tokens, run: sql`select key_out as key, refresh, key_ends_at from door.use_code(${given('code')}, ${given('client')}, ${given('redirect')}, ${given('verifier')})` },
  refresh: { gives: tokens, run: sql`select key_out as key, refresh, key_ends_at from door.refresh(${given('refresh')}, ${given('client')})` },
  signingKey: { gives: z.object({ organisation: z.string(), algorithm: z.string(), public_key: z.string() }), run: sql`select organisation, algorithm, public_key from door.signing_key(${given('key')})` },
  enterSigned: { gives: z.object({ key: z.string(), ends_at: z.date() }), run: sql`select key, ends_at from door.enter_signed(${given('key')}, ${given('subject')}, ${given('email')}, ${given('name')}, ${given('once')}, ${given('until')}, ${given('agent')}, ${given('onlyReads')})` },
  keepOnce: { run: sql`select door.keep_once(${given('print')}, ${given('kind')}, ${given('sealed')}, ${given('seconds')})` },
  takeOnce: { gives: z.object({ sealed: z.string() }), run: sql`select sealed from door.take_once(${given('print')}, ${given('kind')})` },
  endRefresh: { run: sql`select door.end_refresh(${given('key')})` },
})
