import { hostApp, signHostPerson, type Identity, type People, type ProjectOptions } from '@agent-access/client'
import type { Pretend } from '@agent-access/client/testing'

interface Named {
  readonly id: string
  readonly name: string
}
interface Said {
  readonly token: string
  readonly isAgent: boolean
}
const sessionIn = (cookies: string): string => /pretend-session=[^;]+/.exec(cookies)?.[0] ?? ''
export class WithHostApp {
  readonly secret = 'the secret of the host application in tests'
  readonly people: People
  readonly #said = new Map<string, Said>()
  readonly #ended = new Set<string>()
  constructor(own: Pretend, project: ProjectOptions) {
    const host = hostApp({
        ...project,
        project: 'office',
        secret: this.secret,
        signInUrl: 'http://localhost:1/signin',
      }),
      known = new Map<string, Identity>()
    const tokenIn = (request: Request): string | undefined => {
      const token = request.headers.get('authorization')?.replace('Bearer ', '')
      return token?.split('.').length === 3 ? token : undefined
    }
    const notes = <T extends Identity | null>(token: string, found: T, isAgent: boolean): T => {
      if (found !== null) {
        known.set(found.person.id, found)
        this.#said.set(token, { token, isAgent })
      }
      return found
    }
    this.people = {
      kind: own.kind,
      credits: null,
      passes: null,
      handle: (request) => own.handle(request),
      ask: (request) => own.ask(request),
      roleOf: (item, who) => own.roleOf(item, who),
      rules: (organisation) => own.rules(organisation),
      connecting: (who) => own.connecting(who),
      call: (name, input) => own.call(name, input),
      record: (agent, done) => {
        own.record(agent, done)
      },
      recorded: () => own.recorded(),
      identity: async (person) => known.get(person) ?? own.identity(person),
      who: async (request) => {
        const token = tokenIn(request)
        return this.#ended.has(token ?? sessionIn(request.headers.get('cookie') ?? ''))
          ? null
          : token === undefined
            ? own.who(request)
            : notes(token, await host.who(request), false)
      },
      agent: async (request) => {
        const token = tokenIn(request),
          found = token === undefined ? await own.agent(request) : await host.agent(request)
        return token === undefined || found instanceof Response
          ? found
          : this.#ended.has(token)
            ? host.agent(new Request(request.url))
            : notes(token, found, true)
      },
    }
  }
  personIn(office: string, organisation: Named, person: Named): Promise<string> {
    return signHostPerson(this.secret, office, { ...person, organizations: [organisation] })
  }
  agentIn(office: string, organisation: Named, person: Named): Promise<string> {
    return signHostPerson(this.secret, office, {
      ...person,
      organizations: [organisation],
      agent: { id: 'claude', name: 'Claude', organization: organisation.id, scopes: ['read', 'write'] },
    })
  }
  endsSession(cookies: string): void {
    this.#ended.add(sessionIn(cookies))
  }
  ends(which: 'people' | 'agents'): void {
    for (const { token, isAgent } of this.#said.values()) if (isAgent === (which === 'agents')) this.#ended.add(token)
  }
}
