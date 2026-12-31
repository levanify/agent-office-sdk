import { mkdtemp, rm } from 'node:fs/promises'
import { createServer } from 'node:net'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { scratchDatabase, startServer, type ScratchDatabase, type StartOptions, type Started } from '@office/server'
import { chromium, type Browser, type BrowserContext, type Page } from 'playwright-core'
import type { Pretend } from '@agent-access/client/testing'
import { Effect } from 'effect'
import { vi } from 'vitest'
import { startExampleChat } from '../../../../app/src/server/example-chat.ts'
import { Browser as Visitor } from '../server/browser.ts'
import {
  company,
  holderOf,
  idIn,
  joins,
  knows,
  personIn,
  somePeople,
  testDatabase,
  type Caller,
  type Company,
} from '../server/test-office.ts'
import { builtPage } from './built-pages.ts'
import { WithHostApp } from './with-host-app.ts'

const appFolder = await builtPage('app')

export async function freePort(): Promise<number> {
  const server = createServer()
  await new Promise<void>((go) => {
    server.listen(0, '127.0.0.1', go)
  })
  const at = server.address()
  await new Promise<void>((go) => {
    server.close(() => {
      go()
    })
  })
  return typeof at === 'object' && at !== null ? at.port : 0
}
const newChrome = (): Promise<Browser> =>
  chromium.launch({
    channel: 'chrome',
    headless: true,
    args: ['--enable-precise-memory-info', '--js-flags=--expose-gc'],
  })
async function ownDatabase(): Promise<ScratchDatabase> {
  const { owner, password } = await testDatabase()
  return scratchDatabase(owner, password, () => undefined)
}
export interface Window {
  readonly page: Page
  readonly context: BrowserContext
  readonly problems: readonly string[]
}
export interface Size {
  readonly width: number
  readonly height: number
}
const usual: Size = { width: 1280, height: 800 }

export class Site {
  readonly address: string
  readonly database: ScratchDatabase
  readonly #options: StartOptions
  readonly #people: Pretend
  readonly hostApp: WithHostApp
  readonly #folder: string
  #chrome: Browser
  readonly #closing: (() => Promise<void>)[] = []
  #started: Started | undefined
  #nia: Promise<{ readonly id: string; readonly name: string }> | undefined
  #acme: Company | undefined
  #another: Company | undefined
  private constructor(
    options: Omit<StartOptions, 'people'>,
    folder: string,
    database: ScratchDatabase,
    chrome: Browser,
  ) {
    this.#people = somePeople(options.address)
    this.hostApp = new WithHostApp(this.#people, {
      origin: options.address,
      resource: `${options.address}/mcp`,
      scopes: ['read', 'write'],
    })
    this.#options = { ...options, people: () => this.hostApp.people }
    this.#folder = folder
    this.database = database
    this.#chrome = chrome
    this.address = options.address
  }

  static async open(wishes: Partial<Omit<StartOptions, 'people'>> = {}, now?: () => Date): Promise<Site> {
    const [database, chrome, folder, port] = await Promise.all([
      ownDatabase(),
      newChrome(),
      mkdtemp(join(tmpdir(), 'beside-chat-')),
      freePort(),
    ])
    const site = new Site(
      {
        address: `http://localhost:${port}`,
        port,
        host: '127.0.0.1',
        files: join(folder, 'files'),
        appFolder,
        database: { owner: database.owner, password: database.password },
        report: (error) => {
          process.stderr.write(`${error instanceof Error ? (error.stack ?? error.message) : String(error)}\n`)
        },
        tell: () => undefined,
        ...wishes,
        ...(now === undefined ? {} : { now }),
      },
      folder,
      database,
      chrome,
    )
    await site.start()
    return site
  }
  get office(): Started['office'] {
    if (this.#started === undefined) throw new Error('The server is stopped')
    return this.#started.office
  }
  get acme(): Company {
    if (this.#acme === undefined) throw new Error('Make the company first')
    return this.#acme
  }
  async found(): Promise<Company> {
    this.#acme = await company(this.office, 'acme')
    this.#another = await company(this.office, 'another')
    await this.#works()
    return this.#acme
  }
  async start(more: Partial<StartOptions> = {}): Promise<void> {
    this.#started = await startServer({ ...this.#options, ...more })
    knows(this.#started.office, this.#people, this.address)
    await this.#works()
  }
  async #works(): Promise<void> {
    const boss = this.#another?.boss.on(this.office)
    if (boss === undefined) return
    await vi.waitFor(
      async () => {
        const made = idIn(await boss.do('create', { type: 'spreadsheet', title: 'First work' }))
        await boss.edit(made, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[1]] }])
      },
      { timeout: 120_000, interval: 2_000 },
    )
  }
  async stop(): Promise<void> {
    await this.#started?.office.close()
    this.#started = undefined
  }

  async window(size = usual, options: { readonly clipboard?: boolean } = {}): Promise<Window> {
    const wishes = {
        viewport: size,
        ...(options.clipboard === true ? { permissions: ['clipboard-read', 'clipboard-write'] } : {}),
      },
      [first] = await Promise.allSettled([this.#chrome.newContext(wishes)])
    if (first.status === 'rejected') {
      if (this.#chrome.isConnected()) throw first.reason
      this.#chrome = await newChrome()
    }
    const context = first.status === 'fulfilled' ? first.value : await this.#chrome.newContext(wishes),
      page = await context.newPage(),
      problems: string[] = []
    page.setDefaultTimeout(20_000)
    page.on('pageerror', (error) => {
      problems.push(error.stack ?? error.message)
    })
    page.on('console', (message) => {
      if (message.type() === 'error') problems.push(message.text())
    })
    return { page, context, problems }
  }
  async as(who: Caller, path = '/', size = usual): Promise<Window> {
    const made = await this.window(size, { clipboard: true })
    await made.context.addCookies(who.cookies(this.address))
    await made.page.goto(this.address + path)
    return made
  }
  visitor(who: Caller): {
    readonly send: (method: string, path: string, body?: unknown) => ReturnType<Visitor['send']>
  } {
    const visitor = new Visitor(this.address)
    return { send: (method, path, body) => visitor.send(method, path, body, who.shows) }
  }
  async chat(
    folder: string,
    pause?: () => Promise<void>,
    responses?: (request: object, signal: AbortSignal) => Promise<Response>,
    office = this.address,
  ): Promise<string> {
    const port = await freePort(),
      key = { address: this.address, secret: this.hostApp.secret, organisation: { id: this.acme.id, name: 'acme' } },
      address = `http://localhost:${port}`
    await this.stop()
    await this.start({ alsoFrom: [...(this.#options.alsoFrom ?? []), address] })
    const chat = await Effect.runPromise(
      startExampleChat({
        office,
        key,
        port,
        folder,
        ...(responses === undefined
          ? {}
          : { responses: (request, signal) => Effect.promise(() => responses(request, signal)) }),
        person: await this.nia(),
        ...(pause === undefined ? {} : { pause: () => Effect.promise(pause) }),
        report: () => undefined,
      }),
    )
    this.#closing.push(() => Effect.runPromise(chat.close))
    return chat.address
  }
  async nia(): Promise<{ readonly id: string; readonly name: string }> {
    this.#nia ??= joins(this.office, this.acme, 'Nia').then(() => ({ id: personIn(this.acme, 'Nia'), name: 'Nia' }))
    return this.#nia
  }
  async agentOfNia(): Promise<Caller> {
    return holderOf(
      this.office,
      await this.hostApp.agentIn(this.address, { id: this.acme.id, name: 'acme' }, await this.nia()),
    )
  }
  async endsSession(context: BrowserContext): Promise<void> {
    this.hostApp.endsSession((await context.cookies()).map(({ name, value }) => `${name}=${value}`).join('; '))
  }
  async close(): Promise<void> {
    await this.#chrome.close()
    for (const close of this.#closing) await close()
    await this.stop()
    await this.database.drop()
    await rm(this.#folder, { recursive: true, force: true })
  }
}
