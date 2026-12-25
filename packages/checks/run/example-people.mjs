import { pretendPeople } from '@agent-access/client/testing'

export function examplePeople(address) {
  const people = pretendPeople({ origin: address, resource: `${address}/mcp`, scopes: ['read', 'write'] }),
    organisation = people.organization('Example Company')
  return {
    asked: () => people,
    joins(name, role = 'member') {
      const { id, in: within } = people.person(name, organisation)
      people.join(id, organisation, role)
      return { id, name, principal: within(organisation) }
    },
    async signsIn(context, { id }) {
      const [name, ...value] = people.signIn(id).split('=')
      await context.addCookies([{ name, value: value.join('='), url: address }])
    },
    agentOf: ({ id }) => people.allow(id, { name: 'Claude', organization: organisation, scopes: ['read', 'write'] }),
  }
}
