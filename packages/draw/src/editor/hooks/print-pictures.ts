import { Effect } from 'effect'
import { Lifetime } from './lifetime.ts'
import { asked, type Asked } from './page-runner.ts'

export interface PrintedPage {
  readonly address: string
  readonly width: number
  readonly height: number
}
export function printPictures(title: string, pages: readonly PrintedPage[]): Asked<void> {
  return Effect.gen(function* () {
    const frame = document.createElement('iframe')
    frame.setAttribute('aria-hidden', 'true')
    frame.style.cssText = 'position:fixed;width:0;height:0;border:0;visibility:hidden'
    document.body.append(frame)
    const inside = frame.contentWindow
    if (inside === null) return
    const page = inside.document
    const style = page.createElement('style')
    const first = pages.at(0)
    const size = first === undefined ? 'auto' : `${first.width}pt ${first.height}pt`
    style.textContent = `@page{size:${size};margin:0}body{margin:0}img{display:block;width:100%;height:auto;break-after:page}img:last-child{break-after:auto}`
    page.head.append(style)
    page.title = title
    const pictures = pages.map(({ address }) => {
      const picture = page.createElement('img')
      picture.src = address
      page.body.append(picture)
      return picture.decode()
    })
    yield* asked(() => Promise.all(pictures))
    const lifetime = new Lifetime()
    lifetime.listen<WindowEventMap, 'afterprint'>(inside, 'afterprint', () => {
      lifetime.close()
      frame.remove()
    })
    inside.focus()
    inside.print()
  })
}
