import { offsetAt, type MotionPath } from '../model/motion-path.ts'
import type { DeckReader } from '../model/deck.ts'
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
  #cached: { readonly page: SlidePage; readonly frame: BuildFrame } | undefined
  readonly #arrival: Arrival | undefined
  readonly #durations = new Map<string, number>()
  readonly #paths: ReadonlyMap<string, MotionPath>
  readonly #size: DeckReader['size']
  readonly #elapsed = new Map<string, number>()
  readonly #stops = new Map<string, () => void>()
  #version = 0
  #reduced = false
  constructor(builds: readonly Build[], paths: readonly MotionPath[], size: DeckReader['size'], arrival?: Arrival) {
    this.#paths = new Map(paths.map((path) => [path.id, path]))
    this.#size = size
    for (const path of paths)
      this.#durations.set(path.trigger, Math.max(this.#durations.get(path.trigger) ?? 0, path.durationMs))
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
  get version(): number {
    return this.#version
  }
  #changed(): void {
    this.#cached = undefined
    this.#version++
    this.followers.tell('frame')
  }
  trigger(id: string): (() => void) | undefined {
    const duration = this.#durations.get(id)
    if (duration === undefined || this.#at < 0) return undefined
    return () => {
      const life = this.#life
      if (life === undefined) return
      this.#stops.get(id)?.()
      let start: number | undefined
      const tick = (now: number) => {
        start ??= now
        const time = Math.min(now - start, duration)
        this.#elapsed.set(id, time)
        if (time < duration) this.#stops.set(id, life.frame(tick))
        else this.#stops.delete(id)
        this.#changed()
      }
      this.#elapsed.set(id, this.#reduced ? duration : 0)
      if (!this.#reduced) this.#stops.set(id, life.frame(tick))
      this.#changed()
    }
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
    this.#reduced = !motionAllowed(surface)
    if (this.#arrival !== undefined && !this.#reduced) this.#at = -this.#arrival.duration
    if (this.#at < this.length) this.play()
    return () => {
      life.close()
      this.#stops.clear()
      this.#elapsed.clear()
      this.#life = undefined
      this.#stop = undefined
    }
  }
  readonly seek = (at: number): void => {
    this.#stop?.()
    this.#stop = undefined
    this.#at = Math.max(-(this.#arrival?.duration ?? 0), Math.min(this.length, Math.round(at)))
    this.#changed()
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
      this.#changed()
    }
    this.#stop = life.frame(tick)
    this.#changed()
  }
  frame(page: SlidePage): BuildFrame {
    let time = this.#at
    if (this.#cached?.page === page) return this.#cached.frame
    if (time < 0 && this.#arrival !== undefined) {
      const frame = this.#arrival.frame(page, 1 + time / this.#arrival.duration)
      if (frame !== undefined) {
        this.#cached = { page, frame }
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
        const path = this.#paths.get(target),
          elapsed = path === undefined ? undefined : this.#elapsed.get(path.trigger)
        if (path !== undefined && elapsed !== undefined) {
          const delta = offsetAt(path, elapsed, this.#size)
          x += delta.x
          y += delta.y
        }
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
    this.#cached = { page, frame }
    return frame
  }
}
