import { Result } from 'effect'
import { readAs } from '@office/core'
import { Lifetime } from '@office/draw/editor'
import { report } from '../../connection/failure.ts'
import { Store } from '../../connection/store.ts'
import { dress, tellSize } from '../host/dress.ts'
import {
  Cancelled,
  Greeting,
  HostContext,
  ToolInput,
  ToolResult,
  wordsOf,
  type HostCapabilities,
} from '../host/host-forms.ts'
import { HostLine } from '../host/host-line.ts'
import { Sight } from '../host/sight.ts'
import { viewing, type Viewing, type ViewingEvent } from '../states/viewing.ts'
import { FileCalls } from './file-calls.ts'
import { isAsOld, lookFrom, oldIn, OpenReply } from './look-forms.ts'
import { waitFor } from './pace.ts'
import { Sending } from './sending.ts'
import { standing } from './edits-typed.ts'

type OpenInput = (typeof ToolInput.Type)['arguments']

export interface ChatView {
  readonly viewing: Viewing
  readonly address: string | undefined
  readonly canOpen: boolean
  readonly canAsk: boolean
  readonly mode: string
  readonly canFill: boolean
  readonly isDraft: boolean
}
const secondsToGreet = 20,
  secondsToAnswer = 15,
  waitForResult = 8_000,
  longestPlace = 160,
  closed: readonly string[] = ['not_found', 'not_allowed', 'deleted', 'no_session', 'closed']
const words = {
  silent: 'This chat app does not answer',
  alone: 'This page belongs in a chat app',
  stopped: 'This was stopped',
  noTools: 'This chat app cannot show files here',
  gone: 'You have no access to this file any more, or it is gone',
  unreached: 'The file cannot be reached just now',
  notOpened: 'The chat app did not open it. Here is the address',
  asked: 'Sent to the chat',
  notAsked: 'The chat app did not take the question. Type it in the chat',
} as const

export class ChatSession {
  readonly now: Store<ChatView>
  readonly sized: (element: HTMLElement) => () => void
  readonly #page: Window
  readonly #life = new Lifetime()
  readonly #line: HostLine
  readonly #sight: Sight
  #context: HostContext = {}
  #can: HostCapabilities = {}
  #calls: FileCalls | undefined
  #sending: Sending | undefined
  #input: 'stopped' | OpenInput | undefined
  #place: string | undefined
  #round = 0
  #asking = false
  #newest = Promise.resolve(false)
  #quiet = 0
  #stop: () => void = () => undefined
  constructor(page: Window) {
    this.#page = page
    this.now = new Store<ChatView>({
      viewing: viewing.start(undefined),
      address: undefined,
      canOpen: false,
      canAsk: false,
      mode: 'inline',
      canFill: false,
      isDraft: false,
    })
    this.#line = new HostLine(page, this.#life, {
      told: (method, params) => {
        this.#told(method, params)
      },
      leaves: () => {
        this.#life.close()
      },
    })
    this.#sight = new Sight(page.document, this.#life, () => {
      this.#again()
    })
    this.sized = tellSize(this.#life, (size) => {
      this.#line.tell('ui/notifications/size-changed', size)
    })
    if (page.parent === page) this.#say(words.alone, false)
    else void this.#greet()
  }
  readonly does = (event: ViewingEvent): void => {
    const before = this.now.view()
    this.now.put({ ...before, viewing: viewing.step(before.viewing, event) })
  }
  readonly tryAgain = (): void => {
    if (this.#calls === undefined) void this.#greet()
    else void this.#look(this.#place, 'turn')
  }
  readonly turnTo = (place: string): void => {
    this.does({ kind: 'turning', on: true })
    void this.#look(place, 'turn')
  }
  readonly send = (): void => {
    this.#sending?.send()
  }
  readonly answer = (number: number, yes: boolean): void => {
    this.#sending?.answer(number, yes)
  }
  readonly undo = (): void => {
    void this.#sending?.undo()
  }
  readonly openAt = async (address: string): Promise<void> => {
    const answer = await this.#line.ask('ui/open-link', { url: address }, secondsToAnswer)
    if (answer.kind !== 'answered' || isError(answer.result))
      this.does({ kind: 'tell', says: { text: words.notOpened, link: address, isBad: true } })
  }
  readonly open = (): void => {
    const address = this.#addressHere()
    if (address !== undefined) void this.openAt(address)
  }
  readonly fill = async (): Promise<void> => {
    const wanted = this.now.view().mode === 'fullscreen' ? 'inline' : 'fullscreen',
      answer = await this.#line.ask('ui/request-display-mode', { mode: wanted }, secondsToAnswer),
      given = answer.kind === 'answered' ? readAs(HostContext, { displayMode: modeIn(answer.result) }) : undefined
    if (given !== undefined && Result.isSuccess(given) && given.success.displayMode !== undefined)
      this.#dressed(given.success)
  }
  readonly ask = async (question: string): Promise<void> => {
    const { stage, chosen } = this.now.view().viewing,
      part = stage.kind === 'shown' ? stage.look.part : undefined,
      place =
        part === undefined
          ? ''
          : (chosen === undefined ? part.place : (standing(part, chosen)?.place ?? part.place))
              .replace(/\s+/g, ' ')
              .slice(0, longestPlace)
    const answer = await this.#line.ask(
      'ui/message',
      {
        role: 'user',
        content: [
          { type: 'text', text: `${question}\n\n(File ${this.#calls?.file ?? ''}, place ${JSON.stringify(place)})` },
        ],
      },
      secondsToAnswer,
    )
    this.does({
      kind: 'tell',
      says:
        answer.kind === 'answered' && !isError(answer.result)
          ? { text: words.asked }
          : { text: words.notAsked, isBad: true },
    })
  }

  async #greet(): Promise<void> {
    const answer = await this.#line.ask(
        'ui/initialize',
        {
          protocolVersion: '2026-01-26',
          appInfo: { name: 'agent-office', title: 'Agent Office', version: '1' },
          appCapabilities: { availableDisplayModes: ['inline', 'fullscreen'] },
        },
        secondsToGreet,
      ),
      greeting = answer.kind === 'answered' ? readAs(Greeting, answer.result) : undefined
    if (greeting === undefined || Result.isFailure(greeting)) {
      this.#say(words.silent, true)
      return
    }
    const { hostCapabilities = {}, hostContext = {} } = greeting.success
    this.#can = hostCapabilities
    this.#dressed(hostContext)
    this.now.put({
      ...this.now.view(),
      canOpen: hostCapabilities.openLinks !== undefined,
      canAsk: hostCapabilities.message !== undefined,
    })
    this.#line.tell('ui/notifications/initialized')
  }
  #stopOpening(message: string): void {
    if (this.#calls !== undefined) return
    this.#stop()
    this.#input = 'stopped'
    this.#say(message, false)
  }
  #told(method: string, params: unknown): void {
    if (method === 'ui/notifications/host-context-changed') {
      const changed = readAs(HostContext, params)
      if (Result.isSuccess(changed)) this.#dressed(changed.success)
      return
    }
    if (this.#input === 'stopped') return
    if (method === 'ui/notifications/tool-cancelled') {
      this.#stopOpening(Result.getOrUndefined(readAs(Cancelled, params))?.reason ?? words.stopped)
      return
    }
    if (method === 'ui/notifications/tool-input') {
      const input = readAs(ToolInput, params)
      if (Result.isFailure(input) || this.#input !== undefined) return
      this.#input = input.success.arguments
      this.now.put({ ...this.now.view(), isDraft: input.success.arguments.draft !== undefined })
      this.#stop = this.#life.after(waitForResult, () => {
        this.#begin(undefined)
      })
      return
    }
    if (method === 'ui/notifications/tool-result') {
      const result = readAs(ToolResult, params),
        opened = readAs(OpenReply, Result.getOrUndefined(result)?.structuredContent)
      if (Result.isSuccess(result) && result.success.isError === true) {
        this.#stopOpening(wordsOf(result.success).replace(/^[a-z_]+: /, ''))
        return
      }
      if (this.now.view().address === undefined) {
        if (Result.isSuccess(opened)) this.now.put({ ...this.now.view(), address: opened.success.url })
        else if (
          this.#input !== undefined &&
          Result.isSuccess(result) &&
          result.success.structuredContent === undefined
        ) {
          const address = copyAddress(wordsOf(result.success), this.#input)
          if (address !== undefined) this.now.put({ ...this.now.view(), address, canOpen: false })
        }
      }
      this.#begin(Result.getOrUndefined(opened)?.place)
    }
  }
  #begin(place: string | undefined): void {
    if (this.#calls !== undefined || this.#input === undefined || this.#input === 'stopped') return
    if (this.#can.serverTools === undefined) {
      this.#say(words.noTools, false)
      return
    }
    const calls = new FileCalls(this.#line, this.#input.id, this.#input.draft)
    this.#calls = calls
    this.#sending = new Sending({
      calls,
      view: () => this.now.view().viewing,
      does: this.does,
      look: () => this.#look(this.#place, 'fresh'),
    })
    this.#place = this.#input.place ?? place
    void this.#look(this.#place, 'turn')
  }
  #look(place: string | undefined, why: 'turn' | 'fresh' | 'calm'): Promise<boolean> {
    if (why === 'calm' && this.#asking) return this.#newest
    const look = this.#lookNow(place, why)
    this.#newest = look
    return look
  }
  async #lookNow(place: string | undefined, why: 'turn' | 'fresh' | 'calm'): Promise<boolean> {
    const calls = this.#calls,
      { stage } = this.now.view().viewing,
      since = why === 'calm' && stage.kind === 'shown' ? stage.look.revision : undefined
    if (calls === undefined) return false
    const round = ++this.#round
    this.#asking = true
    this.#stop()
    const told = await calls.look(place, since),
      look =
        told.kind === 'done'
          ? await lookFrom(told.reply).catch((error: unknown) => report(error, () => undefined))
          : undefined
    if (!this.#life.open) return false
    if (round !== this.#round) return this.#newest
    this.#asking = false
    if (told.kind === 'refused' && closed.includes(told.code)) {
      this.#round++
      this.#say(this.now.view().viewing.stage.kind === 'shown' ? words.gone : told.message, false)
      return false
    }
    if (told.kind === 'refused' && told.code === 'request_closed') return this.#lookNow(place, 'fresh')
    if (
      told.kind === 'done' &&
      told.reply.view === undefined &&
      stage.kind === 'shown' &&
      !isAsOld(stage.look.old, oldIn(told.reply))
    )
      return this.#lookNow(place, 'fresh')
    const isSame = told.kind === 'done' && told.reply.view === undefined
    if (look !== undefined) {
      this.#place = look.part.place
      this.#quiet = why === 'calm' ? 0 : this.#quiet
      this.does({ kind: 'shown', look })
    } else if (isSame) {
      this.#quiet++
      if (this.now.view().viewing.isBehind) this.does({ kind: 'behind', on: false })
    } else this.#missed(told.kind === 'refused' ? told.message : words.unreached)
    this.#stop = this.#life.after(waitFor(this.#quiet), () => {
      if (this.#sight.isSeen) void this.#look(this.#place, 'calm')
    })
    return look !== undefined || isSame
  }
  #missed(message: string): void {
    this.#quiet += 4
    if (this.now.view().viewing.stage.kind === 'shown') this.does({ kind: 'behind', on: true })
    else this.#say(message, true)
  }
  #again(): void {
    this.#quiet = 0
    void this.#look(this.#place, 'calm')
  }
  #say(says: string, mayTry: boolean): void {
    this.does({ kind: 'said', says, mayTry })
  }
  #dressed(changed: HostContext): void {
    this.#context = {
      ...this.#context,
      ...changed,
      styles: {
        ...this.#context.styles,
        ...changed.styles,
        variables: { ...this.#context.styles?.variables, ...changed.styles?.variables },
      },
    }
    dress(this.#page.document, this.#context)
    this.now.put({
      ...this.now.view(),
      mode: this.#context.displayMode ?? 'inline',
      canFill: this.#context.availableDisplayModes?.includes('fullscreen') === true,
    })
  }
  #addressHere(): string | undefined {
    const {
      address,
      viewing: { stage, chosen },
    } = this.now.view()
    if (address === undefined || !URL.canParse(address)) return undefined
    const url = new URL(address),
      part = stage.kind === 'shown' ? stage.look.part : undefined,
      place = part === undefined ? undefined : chosen === undefined ? part.place : standing(part, chosen)?.place
    if (url.pathname.startsWith('/files/') && place !== undefined) url.searchParams.set('place', place)
    return url.href
  }
}
function copyAddress(text: string, input: OpenInput): string | undefined {
  if (input.draft !== undefined || !input.id.startsWith('a_')) return undefined
  try {
    const reply = Result.getOrUndefined(readAs(OpenReply, JSON.parse(text)))
    if (reply === undefined || reply.draft !== undefined) return undefined
    const url = new URL(reply.url)
    if (url.protocol !== 'https:' && url.protocol !== 'http:') return undefined
    const place = input.place ?? reply.place
    const path =
      '/files/' + encodeURIComponent(input.id) + (place === undefined ? '' : '?place=' + encodeURIComponent(place))
    return url.href === new URL(path, url.origin).href ? url.href : undefined
  } catch (error) {
    if (error instanceof SyntaxError || error instanceof TypeError || error instanceof URIError) return undefined
    throw error
  }
}
const isError = (result: unknown): boolean => Result.getOrUndefined(readAs(ToolResult, result))?.isError === true
const modeIn = (result: unknown): unknown =>
  typeof result === 'object' && result !== null && 'mode' in result ? result.mode : undefined
export const openInChat = (page: Window): ChatSession => new ChatSession(page)
