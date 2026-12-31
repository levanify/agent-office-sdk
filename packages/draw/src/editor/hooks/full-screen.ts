import { Lifetime } from './lifetime.ts'
import { asked, beginWith } from './page-runner.ts'

export const fullScreen =
  (left: () => void, report: () => void) =>
  (element: HTMLDivElement): (() => void) => {
    const lifetime = new Lifetime()
    lifetime.listen<DocumentEventMap, 'fullscreenchange'>(document, 'fullscreenchange', () => {
      if (document.fullscreenElement === null) left()
    })
    beginWith(
      asked(() => element.requestFullscreen()),
      () => undefined,
      report,
    )
    element.focus({ preventScroll: true })
    return () => {
      lifetime.close()
      if (document.fullscreenElement === element)
        beginWith(
          asked(() => document.exitFullscreen()),
          () => undefined,
          report,
        )
    }
  }
