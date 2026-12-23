import { contractVersion, isRefusal, refuse, type Refusal } from '@office/core'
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
import { z } from 'zod'
import { jsonFrom } from '../access/json-from.ts'
import { limits } from '../access/limits.data.ts'
import type { Entered } from '../access/sign-in.ts'
import { actionCalled } from '../actions/handlers.ts'
import { perform, whoCalls, type Reply } from '../actions/perform.ts'
import { bytesOf, refused } from '../http/answers.ts'
import { bearerKey } from '../http/caller.ts'
import type { Doors } from '../http/doors.ts'
import { doorOfMcp } from '../http/oauth-routes.ts'
import { addressOfView, isOurView, typeOfView } from './file-view.ts'
import { previewWords } from './preview-words.ts'
import { toolList, toolNames } from './tool-list.ts'
import { instructions } from './tools.data.ts'

const Pictures = z.array(z.looseObject({ picture: z.string() })).default([])
const failedWith = (no: Refusal): CallToolResult => ({
  isError: true,
  content: [{ type: 'text', text: `${no.refused}: ${no.message}` }],
  structuredContent: { error: { refused: no.refused, message: no.message } },
})
function shown(reply: Reply): CallToolResult {
  const { picture, pictures, view, ...rest } = reply,
    several = Pictures.parse(pictures),
    all = typeof picture === 'string' ? [picture] : several.map((p) => p.picture),
    words = several.map(({ picture: _bytes, ...words }) => words)
  return {
    content: [
      ...all.map((data) => ({ type: 'image' as const, data, mimeType: 'image/png' })),
      {
        type: 'text',
        text: JSON.stringify({
          ...rest,
          ...(view === undefined ? {} : { view: 'Shown to the person in the chat' }),
          ...(words.length === 0 ? {} : { pictures: words }),
        }),
      },
    ],
    structuredContent: { ...reply },
  }
}
function serverFor(doors: Doors, who: Entered, key: string): Server {
  const server = new Server(
    { name: 'agent-office', title: 'Agent Office', version: doors.version },
    {
      capabilities: { tools: {}, resources: {} },
      instructions: `${instructions}${previewWords(doors.types)}\nThe generation is ${who.generation} now.`,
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
  server.setRequestHandler(ListToolsRequestSchema, () => ({ tools: toolList(doors, who).map((t) => ({ ...t })) }))
  server.setRequestHandler(ListResourcesRequestSchema, () => ({ resources: views }))
  server.setRequestHandler(ReadResourceRequestSchema, ({ params }) => {
    const [view] = views
    if (view === undefined || html === undefined || !isOurView(params.uri))
      throw new McpError(ErrorCode.InvalidParams, 'There is no such resource')
    return { contents: [{ uri: params.uri, mimeType: view.mimeType, text: html, _meta: view._meta }] }
  })
  server.setRequestHandler(CallToolRequestSchema, async ({ params }) => {
    const name = actionCalled(params.name)
    if (name === undefined || !toolNames(who, doors).includes(name))
      throw new McpError(ErrorCode.InvalidParams, `There is no tool called ${params.name}`)
    const reply = await perform(doors.desk, { key, door: doorOfMcp(doors) }, name, params.arguments ?? {}).catch(
      (error: unknown) => {
        doors.report(error)
        return refuse(
          doors.mayTryAgain(error) ? 'again' : 'server',
          'We could not finish this. Send the same again, with the same changeId. It is never done twice',
        )
      },
    )
    await doors.whoUses.called(key, name, 'mcp', contractVersion).catch(doors.report)
    return isRefusal(reply) ? failedWith(reply) : shown(reply)
  })
  return server
}

export const mcpRoutes =
  (doors: Doors) =>
  (app: Hono): void => {
    app.all('/mcp', async (c) => {
      const key = bearerKey(c),
        who =
          key === undefined
            ? refuse('no_session', 'Connect this app first')
            : await whoCalls(doors.desk, { key, door: doorOfMcp(doors) })
      if (key === undefined || isRefusal(who)) {
        c.header(
          'www-authenticate',
          `Bearer ${key === undefined ? '' : 'error="invalid_token", '}resource_metadata="${doors.origin}/.well-known/oauth-protected-resource/mcp", scope="read write"`,
        )
        return refused(c, isRefusal(who) ? who : refuse('no_session', 'Connect this app first'))
      }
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
      const server = serverFor(doors, who, key),
        transport = new WebStandardStreamableHTTPServerTransport({ enableJsonResponse: true })
      await server.connect(transport)
      const answer = await transport.handleRequest(
        new Request(c.req.url, { method: 'POST', headers: c.req.raw.headers, body: Buffer.from(bytes) }),
      )
      await server.close()
      return answer
    })
  }
