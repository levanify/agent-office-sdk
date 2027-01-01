import { Invalid, mcpRoute, product, Respond, traceOf, type No } from '@agent-kit/product/effect'
import { contractVersion, isRefusal, readAs, refuse, type Refusal } from '@office/core'
import { Cause, Context, Effect, Result, Schema } from 'effect'
import { jsonFrom } from '../access/json-from.ts'
import { limits } from '../access/limits.data.ts'
import type { Entered } from '../access/visitors.ts'
import { actionCalled } from '../actions/handlers.ts'
import { withPaperwork } from '../actions/paperwork.ts'
import { perform, whoCalls, type Reply } from '../actions/perform.ts'
import { bytesOf, refused } from '../http/answers.ts'
import { bearerKey } from '../http/caller.ts'
import type { Doors } from '../http/doors.ts'
import { everyMethod, type Ask, type Page } from '../http/route.ts'
import { reporting } from '../store/db/trouble.ts'
import { addressOfView, isOurView, typeOfView } from './file-view.ts'
import { forKit, kitItems } from './kit.ts'
import { previewWords } from './preview-words.ts'
import { shortReply } from './short-reply.ts'
import { toolList, toolNames } from './tool-list.ts'
import { instructions } from './tools.data.ts'

class Connected extends Context.Service<
  Connected,
  { readonly who: Entered; readonly key: string; readonly trace: string | null }
>()('office/Connected') {}

const failedWith = (no: Refusal) => ({
  isError: true,
  content: [{ type: 'text', text: `${no.refused}: ${no.message}` }],
  structuredContent: { error: { refused: no.refused, message: no.message } },
})
function shown(reply: Reply) {
  const { pictures, told } = shortReply(reply)
  return {
    content: [
      ...pictures.map((data) => ({ type: 'image' as const, data, mimeType: 'image/png' })),
      { type: 'text', text: JSON.stringify(told) },
    ],
    structuredContent: { ...told },
  }
}
const Called = Schema.Struct({
    name: Schema.String,
    arguments: Schema.optional(Schema.Record(Schema.String, Schema.Unknown)),
  }),
  Uri = Schema.Struct({ uri: Schema.String })
const asked = <T>(method: string, schema: Schema.Codec<T, unknown>, params: unknown): Effect.Effect<T, Invalid> => {
  const read = readAs(schema, params)
  return Result.isSuccess(read)
    ? Effect.succeed(read.success)
    : Effect.fail(new Invalid({ message: `The parameters of ${method} are wrong` }))
}

const call = (doors: Doors) =>
  Effect.fn('tools/call')(function* (params: Readonly<Record<string, unknown>>) {
    const { who, key, trace } = yield* Connected,
      its = yield* asked('tools/call', Called, params),
      name = actionCalled(its.name),
      unknown = new Invalid({ message: `There is no tool called ${its.name}` })
    if (name === undefined) return yield* unknown
    const { input, isOurId } = withPaperwork(name, its.arguments ?? {}, who.generation),
      caller = { key, isOurId, trace }
    if (!toolNames(who, doors).includes(name)) {
      yield* reporting(doors.report)(
        perform(doors.desk, caller, name, input, () => Effect.succeed(refuse('not_allowed', unknown.message))),
      )
      return yield* unknown
    }
    const reply = yield* perform(doors.desk, caller, name, input).pipe(
      Effect.catchCause((cause) =>
        Effect.sync(() => {
          const error = Cause.squash(cause)
          doors.report(error)
          return refuse(
            doors.mayTryAgain(error) ? 'again' : 'server',
            'The outcome is unknown. Check the file and its history before retrying. Reuse a creation ID only with the same input.',
          )
        }),
      ),
    )
    yield* reporting(doors.report)(doors.whoUses.called(key, name, 'mcp', contractVersion))
    return isRefusal(reply) ? failedWith(reply) : { ...shown(reply), ...kitItems(name, reply, doors.types) }
  })

const officeFor = (doors: Doors) => {
  const html = doors.inChat,
    views =
      html === undefined
        ? []
        : [
            {
              uri: addressOfView(html),
              name: 'A file',
              description: 'Shows a file in the chat, where a person can change a number or a text',
              mimeType: typeOfView,
              _meta: { ui: { prefersBorder: true, csp: { connectDomains: [], resourceDomains: [] } } },
            },
          ]
  return product({
    name: 'agent-office',
    title: 'Agent Office',
    version: doors.version,
    instructions: Effect.map(
      Connected,
      ({ who }) =>
        `${instructions}${previewWords(doors.types)}\nYou work in ${who.organisation_id.startsWith('alone:') ? `the files of ${who.person} alone` : who.organisation}.`,
    ),
    actions: [],
    capabilities: { tools: {}, resources: {} },
    methods: {
      'tools/list': () => Effect.map(Connected, ({ who }) => ({ tools: toolList(doors, who).map(forKit) })),
      'resources/list': () => Effect.succeed({ resources: views }),
      'resources/read': (params) =>
        Effect.flatMap(asked('resources/read', Uri, params), ({ uri }) => {
          const [view] = views
          return view === undefined || html === undefined || !isOurView(uri)
            ? Effect.fail(new Invalid({ message: 'There is no such resource' }))
            : Effect.succeed({ contents: [{ uri, mimeType: view.mimeType, text: html, _meta: view._meta }] })
        }),
      'tools/call': call(doors),
    },
  })
}

const sent = (response: Response): Effect.Effect<Response> => Effect.succeed(new Response(response.body, response))
export function mcpPage(doors: Doors): Page {
  const office = officeFor(doors),
    first = (): Refusal => refuse('no_session', 'Connect this app first')
  const answer = Effect.fn('mcp')(function* (
    ask: Ask,
  ): Effect.fn.Return<Response, Effect.Error<ReturnType<typeof perform>> | No> {
    const key = bearerKey(ask, doors),
      who = key === undefined ? first() : yield* whoCalls(doors.desk, { key })
    if (key === undefined || isRefusal(who)) return refused(isRefusal(who) ? who : first())
    if (ask.request.method !== 'POST') return new Response(null, { status: 405, headers: { allow: 'POST' } })
    const bytes = yield* bytesOf(ask.request, limits.bytes.request)
    if (isRefusal(bytes)) return refused(bytes)
    const read = jsonFrom(bytes),
      calls = Array.isArray(read) ? read.length : 1
    if (isRefusal(read)) return refused(read)
    if (
      calls > limits.callsInOneMessage ||
      !doors.pace.isWithin('key', key, calls - 1) ||
      !doors.pace.isWithin('person', `${who.organisation_id} ${who.person_id}`, calls - 1) ||
      !doors.pace.isWithin('organisation', who.organisation_id, calls - 1, who.requests ?? undefined)
    )
      return refused(refuse('too_many', 'This is too much at once. Send fewer calls'))
    const connected = { who, key, trace: traceOf(ask.request) },
      route = mcpRoute(office, {
        by: () => Effect.succeed({ scopes: [], services: Context.make(Connected, connected) }),
      })
    return yield* route.handler({ ...ask, text: Effect.succeed(Buffer.from(bytes).toString('utf8')) })
  })
  return {
    method: everyMethod,
    path: '/mcp',
    answer: (ask) =>
      doors.people.agent(ask.request).pipe(
        Effect.as(undefined),
        Effect.catchTag('Respond', ({ response }) => Effect.succeed(response)),
        Effect.flatMap((signIn) => (signIn === undefined ? answer(ask) : sent(signIn))),
        Effect.catchIf(
          (no) => no instanceof Respond,
          ({ response }) => sent(response),
        ),
      ),
  }
}
