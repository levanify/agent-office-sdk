import { createServer, type Server } from 'node:http'
import { scheduler } from 'node:timers/promises'
import { PREFIX_META } from '@agent-kit/product/panel'
import {
  Client,
  StreamableHTTPClientTransport,
  type CallToolResult,
  type Transport,
} from '@modelcontextprotocol/client'
import { AppBridge, type McpUiHostCapabilities, type McpUiHostContext } from '@modelcontextprotocol/ext-apps/app-bridge'
import type { FrameLocator, Page } from 'playwright-core'
import { Schema } from 'effect'
import { giving } from '@office/core'
import type { Caller } from '../server/test-office.ts'
import { hostPage, sandboxPage, strictest } from './chat-pages.ts'
import type { Site, Size, Window } from './site.ts'

type Wire =
  NonNullable<Transport['onmessage']> extends (message: infer Message, ...more: never) => void ? Message : never
type Asked = Parameters<NonNullable<AppBridge['oncalltool']>>[0]
type Hears = Partial<
  Pick<
    AppBridge,
    | 'oncalltool'
    | 'onopenlink'
    | 'onmessage'
    | 'onrequestdisplaymode'
    | 'onsizechange'
    | 'onsandboxready'
    | 'oninitialized'
  >
>
export interface Wishes {
  readonly can?: McpUiHostCapabilities
  readonly context?: McpUiHostContext
  readonly size?: Size
  readonly input?: Readonly<Record<string, unknown>>
  readonly cancelled?: string
  readonly opening?: (result: CallToolResult) => CallToolResult
  readonly twice?: boolean
  readonly toolsAre?: string
  readonly answers?: (asked: Asked, go: () => Promise<CallToolResult>) => Promise<CallToolResult>
  readonly greets?: () => Promise<void>
}
export const everything: McpUiHostCapabilities = {
  openLinks: {},
  serverTools: {},
  message: { text: {} },
  updateModelContext: { text: {} },
  logging: {},
}
const asWire = Schema.declare(
    (given): given is Wire => typeof given === 'object' && given !== null && 'jsonrpc' in given,
  ),
  Resource = Schema.Struct({
    contents: Schema.Array(
      Schema.Struct({
        text: Schema.String,
        mimeType: Schema.Literal('text/html;profile=mcp-app'),
        _meta: giving({ ui: giving({}) }),
      }),
    ).check(Schema.isBetweenLength(1, 1)),
  })
const Meta = giving({ ui: giving({ resourceUri: Schema.String.check(Schema.isStartingWith('ui://')) }) })
const Styles = Schema.declare(
  (given): given is NonNullable<McpUiHostContext['styles']> =>
    typeof given === 'object' && given !== null && 'variables' in given,
)
export const styled = (variables: Readonly<Record<string, string>>): NonNullable<McpUiHostContext['styles']> =>
  Schema.decodeUnknownSync(Styles)({ variables })
export const said = (result: CallToolResult): Readonly<Record<string, unknown>> =>
  Schema.decodeUnknownSync(Schema.Record(Schema.String, Schema.Unknown))(result.structuredContent)

interface Serving {
  readonly server: Server
  readonly address: string
}
async function serving(page: () => string, rules: string | undefined): Promise<Serving> {
  const server = createServer((request, response) => {
    response
      .writeHead(request.url === '/favicon.ico' ? 404 : 200, {
        'content-type': 'text/html; charset=utf-8',
        'cache-control': 'no-store',
        ...(rules === undefined ? {} : { 'content-security-policy': rules }),
      })
      .end(page())
  })
  await new Promise<void>((go) => {
    server.listen(0, '127.0.0.1', go)
  })
  return {
    server,
    address: `http://localhost:${Schema.decodeUnknownSync(Schema.Struct({ port: Schema.Finite }))(server.address()).port}`,
  }
}

export interface Shown extends Window {
  readonly view: FrameLocator
  readonly bridge: AppBridge
  readonly asked: readonly string[]
  readonly opened: readonly string[]
  readonly written: readonly string[]
  readonly calls: readonly Asked[]
  readonly sizes: readonly { readonly width?: number | undefined; readonly height?: number | undefined }[]
  readonly firstPicture: () => Promise<number>
}

export class ChatApp {
  readonly client: Client
  readonly #site: Site
  readonly #servers: readonly Server[]
  readonly #host: string
  readonly html: string
  private constructor(site: Site, client: Client, servers: readonly Server[], host: string, html: string) {
    this.#site = site
    this.client = client
    this.#servers = servers
    this.#host = host
    this.html = html
  }
  static async connect(site: Site, who: Caller): Promise<ChatApp> {
    const client = new Client({ name: 'a-chat-app', version: '1.0.0' }),
      host: Serving = await serving(() => hostPage(sandbox.address), undefined),
      sandbox: Serving = await serving(() => sandboxPage(host.address), strictest)
    await client.connect(
      new StreamableHTTPClientTransport(new URL(`${site.address}/mcp`), {
        requestInit: { headers: who.shows },
      }),
    )
    const open = (await client.listTools()).tools.find(({ name }) => name === 'open'),
      {
        contents: [page],
      } = Schema.decodeUnknownSync(Resource)(
        await client.readResource({ uri: Schema.decodeUnknownSync(Meta)(open?._meta).ui.resourceUri }),
      )
    return new ChatApp(site, client, [host.server, sandbox.server], host.address, page?.text ?? '')
  }
  readonly call = async (name: string, args: Readonly<Record<string, unknown>>): Promise<CallToolResult> =>
    await this.client.callTool({ name, arguments: { ...args } })
  async show(input: Readonly<Record<string, unknown>>, wishes: Wishes = {}): Promise<Shown> {
    const {
      can = everything,
      context = { theme: 'light' },
      size = { width: 924, height: 1000 },
      answers = (_: Asked, go: () => Promise<CallToolResult>) => go(),
      twice = false,
      toolsAre,
    } = wishes
    const window = await this.#site.window(size),
      { page } = window,
      asked: string[] = [],
      opened: string[] = [],
      written: string[] = [],
      calls: Asked[] = [],
      sizes: Shown['sizes'][number][] = []
    page.on('request', (request) => {
      const to = request.url()
      if (!to.startsWith('data:') && !/\/(sandbox\.html)?$/.test(to)) asked.push(to)
    })
    const result = await this.call('open', input),
      bridge = new AppBridge(null, { name: 'a-chat-app', version: '1.0.0' }, can, { hostContext: context }),
      wire = await wired(page, twice)
    let sentAt = 0
    const tell = async (): Promise<void> => {
      await wishes.greets?.()
      sentAt = performance.now()
      await bridge.sendToolInput({ arguments: { ...input } })
      await (wishes.cancelled === undefined
        ? bridge.sendToolResult(wishes.opening?.(result) ?? result)
        : bridge.sendToolCancelled({ reason: wishes.cancelled }))
    }
    const hears: Hears = {
      ...(can.serverTools === undefined
        ? {}
        : {
            oncalltool: async (params) => {
              calls.push(params)
              return answers(params, async () => await this.call(params.name, params.arguments ?? {}))
            },
          }),
      ...(can.openLinks === undefined
        ? {}
        : {
            onopenlink: ({ url }) => {
              opened.push(url)
              return Promise.resolve({})
            },
          }),
      ...(can.message === undefined
        ? {}
        : {
            onmessage: ({ content }) => {
              written.push(content.map((c) => (c.type === 'text' ? c.text : '')).join(''))
              return Promise.resolve({})
            },
          }),
      onrequestdisplaymode: async ({ mode }) => {
        const now = context.availableDisplayModes?.includes(mode) === true ? mode : 'inline'
        await page.evaluate(`document.body.classList.toggle('full', ${now === 'fullscreen'})`)
        await bridge.sendHostContextChange({ displayMode: now, containerDimensions: now === 'fullscreen' ? size : {} })
        return { mode: now }
      },
      onsizechange: (its) => {
        sizes.push(its)
        const most = context.containerDimensions
        if (its.height === undefined || (most !== undefined && 'height' in most)) return
        page
          .evaluate(`document.body.classList.contains('full') || (outer.style.height = '${its.height}px')`)
          .catch((error: unknown) => {
            if (
              page.isClosed() &&
              error instanceof Error &&
              error.message.endsWith('Target page, context or browser has been closed')
            )
              return
            throw error
          })
      },
      onsandboxready: () => {
        void bridge.sendSandboxResourceReady({
          html:
            toolsAre === undefined
              ? this.html
              : this.html.replace('<head>', `<head><meta name="${PREFIX_META}" content="${toolsAre}">`),
          csp: { connectDomains: [], resourceDomains: [] },
        })
      },
      oninitialized: () => {
        void tell()
      },
    }
    Object.assign(bridge, hears)
    await page.goto(this.#host)
    await page.evaluate(
      `document.body.className = ${JSON.stringify(context.theme ?? 'light')}; ${context.containerDimensions !== undefined && 'height' in context.containerDimensions ? `outer.style.height = '${context.containerDimensions.height}px'` : ''}`,
    )
    await bridge.connect(wire)
    await page.evaluate('begin()')
    const view = page.frameLocator('#outer').frameLocator('iframe')
    return {
      ...window,
      view,
      bridge,
      asked,
      opened,
      written,
      calls,
      sizes,
      firstPicture: async () => {
        await view.locator('.chat-drawing').first().waitFor()
        while (
          !(await view
            .locator('.chat-drawing')
            .first()
            .evaluate((image) => image instanceof HTMLImageElement && image.complete && image.naturalWidth > 0))
        )
          await scheduler.wait(5)
        return Math.round(performance.now() - sentAt)
      },
    }
  }
  async close(): Promise<void> {
    await this.client.close()
    for (const server of this.#servers) {
      server.closeAllConnections()
      await new Promise<void>((go) => {
        server.close(() => {
          go()
        })
      })
    }
  }
}
async function wired(page: Page, twice: boolean): Promise<Transport> {
  const transport: Transport = {
    start: () => Promise.resolve(),
    send: async (message) => {
      const words = `tell(${JSON.stringify(message)})`,
        isAnswer = 'id' in message
      if (!page.isClosed()) await page.evaluate(twice && isAnswer ? `${words}; ${words}` : words)
    },
    close: () => Promise.resolve(),
  }
  await page.exposeFunction('hears', (message: string) => {
    transport.onmessage?.(Schema.decodeUnknownSync(asWire)(JSON.parse(message)))
  })
  return transport
}
