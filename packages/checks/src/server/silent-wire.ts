import { connect, createServer, type Server, type Socket } from 'node:net'

interface Wire { readonly near: Socket; readonly far: Socket }
export class SilentWire {
  readonly #server: Server
  readonly #wires = new Set<Wire>()
  readonly #itsWires = new Set<Wire>()
  readonly #about: string
  #isSilent = false
  constructor(to: { readonly host: string; readonly port: number }, about = '') {
    this.#about = about
    this.#server = createServer((near) => {
      const wire: Wire = { near, far: connect(to) }
      this.#wires.add(wire)
      near.on('data', (part) => { if (part.includes(this.#about)) this.#itsWires.add(wire); if (!this.#isCut(wire)) wire.far.write(part) })
      wire.far.on('data', (part) => { if (!this.#isCut(wire)) near.write(part) })
      for (const [one, other] of [[near, wire.far], [wire.far, near]] as const) {
        one.on('error', () => { other.destroy() })
        one.on('close', () => { if (!this.#isCut(wire)) other.destroy() })
      }
    })
  }
  async start(): Promise<number> {
    await new Promise<void>((go) => { this.#server.listen(0, '127.0.0.1', go) })
    const at = this.#server.address()
    return typeof at === 'object' && at !== null ? at.port : 0
  }
  carriesNothing(): void { this.#isSilent = true }
  carriesAgain(): void { const cut = [...this.#wires].filter((wire) => this.#isCut(wire)); this.#isSilent = false; for (const { near, far } of cut) { near.destroy(); far.destroy() } }
  async stop(): Promise<void> { for (const { near, far } of this.#wires) { near.destroy(); far.destroy() } await new Promise<void>((go) => { this.#server.close(() => { go() }) }) }
  #isCut(wire: Wire): boolean { return this.#isSilent && this.#itsWires.has(wire) }
}
