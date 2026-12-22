import type { Instruction } from '@office/draw'
import type { Arrival } from './morph-playback.ts'
import { Followers, Lifetime, motionAllowed } from '@office/draw/editor'
import { motionAt, type Build } from '../model/builds.ts'
import type { SlidePage } from './page-drawings.ts'

interface Placement {
  readonly opacity: number
  readonly matrix: readonly [number, number, number, number, number, number]
}
export interface BuildFrame {
  readonly instructions: readonly Instruction[]
  readonly placements: ReadonlyMap<string, Placement>
}
export class BuildPlayback {
  readonly length: number
  readonly followers = new Followers()
  readonly #tracks: ReadonlyMap<string, readonly Build[]>
  #at = 0
  #life: Lifetime | undefined
  #stop: (() => void) | undefined
  #cached: { readonly page: SlidePage; readonly at: number; readonly frame: BuildFrame } | undefined
  readonly #arrival: Arrival | undefined
  constructor(builds: readonly Build[], arrival?: Arrival) {
    this.#arrival = arrival
    const last = builds.at(-1)
    this.length = last === undefined ? 0 : last.startMs + last.durationMs
    const tracks = new Map<string, Build[]>()
    for (const build of builds) {
      const current = tracks.get(build.id) ?? []
      current.push(build)
      tracks.set(build.id, current)
    }
    this.#tracks = tracks
  }
  get at(): number {
    return this.#at
  }
  get playing(): boolean {
    return this.#stop !== undefined
  }
  readonly mount = (surface: HTMLDivElement | null): (() => void) | undefined => {
    if (surface === null) return undefined
    const life = new Lifetime()
    this.#life = life
    if (this.#arrival !== undefined && motionAllowed(surface)) this.#at = -this.#arrival.duration
    if (this.#at < this.length) this.play()
    return () => {
      life.close()
      this.#life = undefined
      this.#stop = undefined
    }
  }
  readonly seek = (at: number): void => {
    this.#stop?.()
    this.#stop = undefined
    this.#at = Math.max(0, Math.min(this.length, Math.round(at)))
    this.followers.tell('frame')
  }
  readonly play = (): void => {
    const life = this.#life
    if (life === undefined) return
    this.#stop?.()
    if (this.#at >= this.length) this.#at = 0
    const start = this.#at
    let since: number | undefined
    const tick = (now: number): void => {
      since ??= now
      this.#at = Math.min(this.length, Math.round(start + now - since))
      this.#stop = this.#at < this.length ? life.frame(tick) : undefined
      this.followers.tell('frame')
    }
    this.#stop = life.frame(tick)
    this.followers.tell('frame')
  }
  frame(page: SlidePage, time = this.#at): BuildFrame {
    if (this.#cached?.at === time && this.#cached.page === page) return this.#cached.frame
    if (time < 0 && this.#arrival !== undefined) {
      const frame = this.#arrival.frame(page, 1 + time / this.#arrival.duration)
      if (frame !== undefined) {
        this.#cached = { page, at: time, frame }
        return frame
      }
      time = 0
    }
    const spots = new Map(page.spots.map((s) => [s.id, s]))
    const placements = new Map<string, Placement>()
    const instructions: Instruction[] = [...page.drawn.background, ...page.drawn.behind.flatMap((s) => s.instructions)]
    for (const shape of page.drawn.shapes) {
      const id = shape.id
      if (id === undefined) {
        instructions.push(...shape.instructions)
        continue
      }
      let opacity = 1,
        scale = 1,
        x = 0,
        y = 0
      for (const target of [id, ...(spots.get(id)?.groups ?? []).toReversed()]) {
        const builds = this.#tracks.get(target),
          box = spots.get(target)?.position
        if (builds === undefined || box === undefined) continue
        const current = motionAt(builds, [target], time)
        x = x * current.scale + (box.x + box.width / 2) * (1 - current.scale)
        y = y * current.scale + (box.y + box.height / 2) * (1 - current.scale)
        scale *= current.scale
        opacity *= current.opacity
      }
      const matrix = [scale, 0, 0, scale, x, y] as const
      placements.set(id, { opacity, matrix })
      if (opacity !== 0) instructions.push({ kind: 'group', matrix, opacity, inside: shape.instructions })
    }
    const frame = { instructions, placements }
    this.#cached = { page, at: time, frame }
    return frame
  }
}
