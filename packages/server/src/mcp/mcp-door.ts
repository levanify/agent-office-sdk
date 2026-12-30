import { traceOf } from '@agent-access/client'
import { actions, contractVersion, isRefusal, refuse, type Refusal } from '@office/core'
import { Server } from '@modelcontextprotocol/sdk/server/index.js'
import { WebStandardStreamableHTTPServerTransport } from '@modelcontextprotocol/sdk/server/webStandardStreamableHttp.js'
import {
  CallToolRequestSchema,
  ErrorCode,
  ListResourcesRequestSchema,
  ListToolsRequestSchema,
  McpError,
  ReadResourceRequestSchema,
  type CallToolResult,
} from '@modelcontextprotocol/sdk/types.js'
import type { Hono } from 'hono'
import { jsonFrom } from '../access/json-from.ts'
import { limits } from '../access/limits.data.ts'
import type { Entered } from '../access/visitors.ts'
import { actionCalled } from '../actions/handlers.ts'
import { perform, whoCalls, type Reply } from '../actions/perform.ts'
import { bytesOf, refused } from '../http/answers.ts'
import { bearerKey } from '../http/caller.ts'
import type { Doors } from '../http/doors.ts'
import { addressOfView, isOurView, typeOfView } from './file-view.ts'
import { forKit, kitItems, recorded, type Called } from './kit.ts'
import { withPaperwork } from '../actions/paperwork.ts'
import { previewWords } from './preview-words.ts'
import { shortReply } from './short-reply.ts'
import { toolList, toolNames } from './tool-list.ts'
import { instructions } from './tools.data.ts'

const failedWith = (no: Refusal): CallToolResult => ({
  isError: true,
  content: [{ type: 'text', text: `${no.refused}: ${no.message}` }],
  structuredContent: { error: { refused: no.refused, message: no.message } },
})
function shown(reply: Reply): CallToolResult {
  const { pictures, told } = shortReply(reply)
  return {
    content: [
      ...pictures.map((data) => ({ type: 'image' as const, data, mimeType: 'image/png' })),
      { type: 'text', text: JSON.stringify(told) },
    ],
    structuredContent: { ...told },
  }
}
function serverFor(doors: Doors, who: Entered, key: string, called: Called): Server {
  const server = new Server(
    { name: 'agent-office', title: 'Agent Office', version: doors.version },
    {
      capabilities: { tools: {}, resources: {} },
      instructions: `${instructions}${previewWords(doors.types)}\nYou work in ${who.organisation_id.startsWith('alone:') ? `the files of ${who.person} alone` : who.organisation}.`,
    },
  )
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
  server.setRequestHandler(ListToolsRequestSchema, () => ({ tools: toolList(doors, who).map(forKit) }))
  server.setRequestHandler(ListResourcesRequestSchema, () => ({ resources: views }))
  server.setRequestHandler(ReadResourceRequestSchema, ({ params }) => {
    const [view] = views
    if (view === undefined || html === undefined || !isOurView(params.uri))
      throw new McpError(ErrorCode.InvalidParams, 'There is no such resource')
    return { contents: [{ uri: params.uri, mimeType: view.mimeType, text: html, _meta: view._meta }] }
  })
  server.setRequestHandler(CallToolRequestSchema, async ({ params }) => {
    const name = actionCalled(params.name),
      unknown = new McpError(ErrorCode.InvalidParams, `There is no tool called ${params.name}`)
    if (name === undefined) throw unknown
    const result = await recorded(called, name, params.arguments?.['id'], async () => {
      if (!toolNames(who, doors).includes(name)) return { outcome: 'denied', gives: undefined }
      const { input, isOurId } = withPaperwork(name, params.arguments ?? {}, who.generation),
        state = { isLost: false }
      const reply = await perform(doors.desk, { key, isOurId }, name, input).catch((error: unknown) => {
        doors.report(error)
        state.isLost = true
        return refuse(
          doors.mayTryAgain(error) ? 'again' : 'server',
          'The outcome is unknown. Check the file and its history before retrying. Reuse a creation ID only with the same input.',
        )
      })
      await doors.whoUses.called(key, name, 'mcp', contractVersion).catch(doors.report)
      if (!isRefusal(reply))
        return { outcome: 'ok', id: reply['id'], gives: { ...shown(reply), ...kitItems(name, reply, doors.types) } }
      return {
        outcome: !state.isLost ? 'refused' : actions[name].kind === 'reads' ? 'failed' : 'unconfirmed',
        gives: failedWith(reply),
      }
    })
    if (result === undefined) throw unknown
    return result
  })
  return server
}

export const mcpRoutes =
  (doors: Doors) =>
  (app: Hono): void => {
    app.all('/mcp', async (c) => {
      const agent = await doors.people.agent(c.req.raw)
      if (agent instanceof Response) return new Response(agent.body, agent)
      const key = bearerKey(c, doors),
        who = key === undefined ? refuse('no_session', 'Connect this app first') : await whoCalls(doors.desk, { key })
      if (key === undefined || isRefusal(who))
        return refused(c, isRefusal(who) ? who : refuse('no_session', 'Connect this app first'))
      if (c.req.method !== 'POST') {
        c.header('allow', 'POST')
        return c.body(null, 405)
      }
      const bytes = await bytesOf(c.req.raw, limits.bytes.request)
      if (isRefusal(bytes)) return refused(c, bytes)
      const asked = jsonFrom(bytes),
        calls = Array.isArray(asked) ? asked.length : 1
      if (isRefusal(asked)) return refused(c, asked)
      if (
        calls > limits.callsInOneMessage ||
        !doors.pace.isWithin('key', key, calls - 1) ||
        !doors.pace.isWithin('person', `${who.organisation_id} ${who.person_id}`, calls - 1) ||
        !doors.pace.isWithin('organisation', who.organisation_id, calls - 1, who.requests ?? undefined)
      )
        return refused(c, refuse('too_many', 'This is too much at once. Send fewer calls'))
      const server = serverFor(doors, who, key, { people: doors.people, agent, trace: traceOf(c.req.raw) }),
        transport = new WebStandardStreamableHTTPServerTransport({ enableJsonResponse: true })
      await server.connect(transport)
      const answer = await transport.handleRequest(
        new Request(c.req.url, { method: 'POST', headers: c.req.raw.headers, body: Buffer.from(bytes) }),
      )
      await server.close()
      return answer
    })
  }
